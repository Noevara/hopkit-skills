"""保险产品性价比对比：读产品清单（产品、险种、被保人年龄、性别、保额、年保费、保障期年、
缴费期年、轻症/中症/特疾/身故责任、免赔额），算每万元保额年保费、总缴保费、杠杆倍数、
责任覆盖分（按险种权重）、成本效率分和性价比分，按「险种 + 年龄段」分组排名。
查保额为负或为 0、保费为负或为 0、年龄越界（0–100）、保额低于该险种常见线、责任全无、
同一产品同年龄重复。出对比表、分组排名、汇总三份 Excel。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

import hk_route as hk

_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

D = Decimal
Q1 = D("0.1")
Q2 = D("0.01")

TYPES = ("重疾", "医疗", "意外", "寿险")
BANDS = ("0-17", "18-40", "41-60", "61+")

# 保额常见线（低于就提示）
AMOUNT_LINE = {"重疾": D(100000), "医疗": D(1000000), "意外": D(100000), "寿险": D(100000)}

# 每万元保额年保费的参考线（元/万元·年）：达到或低于参考线，成本效率分满分
BENCH = {"重疾": D(120), "医疗": D(1), "意外": D(3), "寿险": D(15)}

# 责任覆盖分权重（按险种，四项相加 = 100）
WEIGHTS = {
    "重疾": {"mild": 15, "moderate": 20, "special": 25, "death": 40},
    "医疗": {"mild": 10, "moderate": 10, "special": 60, "death": 20},
    "意外": {"mild": 10, "moderate": 10, "special": 25, "death": 55},
    "寿险": {"mild": 5, "moderate": 5, "special": 10, "death": 80},
}
RESP_CN = {"mild": "轻症", "moderate": "中症", "special": "特疾", "death": "身故"}

DISCLAIM = ("性价比分只按表里的保额、保费、缴费期和四项责任算，不是保险建议、不推荐具体产品；"
            "保额、保费、责任以合同条款和最新投保页面为准，价格和承保条件会变。")

# ---------- 表头 ----------

COLS = {
    "product": ("产品", "产品名称", "产品名", "产品简称", "方案", "计划", "险种名称"),
    "type": ("险种", "类型", "产品类型", "类别", "险别", "保障类型"),
    "age": ("被保人年龄", "投保年龄", "被保险人年龄", "年龄", "承保年龄"),
    "sex": ("性别", "被保人性别", "被保险人性别"),
    "amount": ("保额", "保险金额", "基本保额", "保障额度", "额度", "身故保额", "保额元"),
    "premium": ("年保费", "保费", "年缴保费", "年交保费", "首年保费", "每年保费", "保费元"),
    "cover": ("保障期年", "保障期", "保障年限", "保障期限", "保险期间", "保到几岁"),
    "pay": ("缴费期年", "缴费期", "缴费年限", "交费期", "交费年限", "缴费年期"),
    "mild": ("轻症责任", "轻症", "轻症保障", "轻度重疾", "轻症赔付"),
    "moderate": ("中症责任", "中症", "中症保障", "中度重疾", "中症赔付"),
    "special": ("特疾责任", "特疾", "特定疾病", "特疾保障", "特定疾病责任"),
    "death": ("身故责任", "身故", "身故保障", "身故赔付", "寿险责任"),
    "ded": ("免赔额", "免赔", "起赔额", "免赔金额"),
}
ORDER = ["product", "type", "age", "sex", "amount", "premium", "cover", "pay",
         "mild", "moderate", "special", "death", "ded"]
CN = {"product": "产品", "type": "险种", "age": "被保人年龄", "sex": "性别", "amount": "保额",
      "premium": "年保费", "cover": "保障期年", "pay": "缴费期年", "mild": "轻症责任",
      "moderate": "中症责任", "special": "特疾责任", "death": "身故责任", "ded": "免赔额"}
REQUIRED = ("product", "type", "age", "amount", "premium", "pay",
            "mild", "moderate", "special", "death")

EXACT_YES = {"有", "是", "含", "√", "✓", "y", "yes", "true", "1", "对", "支持", "保障"}
EXACT_NO = {"无", "否", "没有", "没", "不", "×", "✗", "n", "no", "false", "0", "—", "-",
            "/", "／"}


def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def detect_columns(headers):
    hs = [norm(h) for h in headers]
    found, used = {}, set()
    for role in ORDER:
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            if h in COLS[role]:
                found[role] = i
                used.add(i)
                break
    cand = []
    for ri, role in enumerate(ORDER):
        if role in found:
            continue
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            hit = [a for a in COLS[role] if a in h]
            if hit:
                cand.append((-max(len(a) for a in hit), ri, i, role))
    for _, _, i, role in sorted(cand):
        if role in found or i in used:
            continue
        found[role] = i
        used.add(i)
    return found


def score_header(cols):
    if "product" not in cols or "type" not in cols or "amount" not in cols:
        return -1
    return len(cols) + 2 * sum(1 for r in REQUIRED if r in cols)


def find_header(rows):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r)
        sc = score_header(cols)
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
        elif "产品清单" in wb.sheetnames:
            names = ["产品清单"]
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


def load_book(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    sheets = open_book(f, getattr(a, "sheet", None))
    if getattr(a, "sheet", None):
        name, rows = sheets[0]
    else:
        best = (-1, None)
        for nm, rows in sheets:
            _, _, sc = find_header(rows)
            if sc > best[0]:
                best = (sc, (nm, rows))
        if best[0] < 0:
            raise hk.UserError("没找到产品清单：表头里至少要有「产品」「险种」「保额」三列")
        name, rows = best[1]
    hrow, cols, sc = find_header(rows)
    if hrow is None:
        raise hk.UserError(f"「{name}」里没找到产品表头：需要「产品」「险种」「被保人年龄」"
                           "「保额」「年保费」「缴费期年」和四项责任列，表头放在前几行，别合并单元格")
    missing = [CN[r] for r in REQUIRED if r not in cols]
    if missing:
        raise hk.UserError(f"「{name}」缺这几列：{'、'.join(missing)}；"
                           "表头照「产品 / 险种 / 被保人年龄 / 保额 / 年保费 / 缴费期年 / "
                           "轻症责任 / 中症责任 / 特疾责任 / 身故责任」写，先跑 sample 看一眼")
    return f, name, rows, hrow, cols


# ---------- 取值 ----------

def parse_int(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, int):
        return v
    if isinstance(v, float):
        return int(v) if float(v).is_integer() else None
    s = str(v).strip().replace(",", "").replace("，", "")
    m = re.fullmatch(r"([+-]?\d+)\s*(岁|年|天)?", s)
    if m:
        return int(m.group(1))
    return None


def parse_money(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return D(str(v))
    s = str(v).strip().replace(",", "").replace("，", "").replace("元", "")
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)\s*(万|w|W)?", s)
    if not m:
        return None
    x = D(m.group(1))
    if m.group(2):
        x *= 10000
    return x


def norm_type(v):
    s = norm(v)
    if not s:
        return None
    if "重疾" in s or "重大疾病" in s or "大病" in s:
        return "重疾"
    if "医疗" in s or "住院" in s or "门诊" in s or "百万" in s:
        return "医疗"
    if "意外" in s:
        return "意外"
    if "寿险" in s or "定期寿" in s or "终身寿" in s:
        return "寿险"
    return None


def norm_sex(v):
    s = norm(v)
    if not s:
        return ""
    if s in ("男", "男性", "m", "male", "先生"):
        return "男"
    if s in ("女", "女性", "f", "female", "女士"):
        return "女"
    if "男" in s:
        return "男"
    if "女" in s:
        return "女"
    return ""


def parse_yes(v):
    """责任列：有/无、含/不含、√/×、1/0、赔付金额。认不出返回 None。"""
    if v is None:
        return None
    if isinstance(v, bool):
        return v
    if isinstance(v, (int, float)):
        return float(v) > 0
    s = norm(v)
    if not s:
        return None
    if s in EXACT_NO:
        return False
    if s in EXACT_YES:
        return True
    if re.fullmatch(r"[+-]?\d+(?:\.\d+)?\s*(?:万|w)?", s):
        x = parse_money(s)
        return x is not None and x > 0
    for k in ("不包含", "不含", "不保障", "不保", "没有", "无", "否", "不"):
        if k in s:
            return False
    for k in ("包含", "含", "有", "√", "✓", "支持", "保障", "赔付", "是"):
        if k in s:
            return True
    return None


def age_band(age):
    if age is None:
        return ""
    if age <= 17:
        return "0-17"
    if age <= 40:
        return "18-40"
    if age <= 60:
        return "41-60"
    return "61+"


def dec(x):
    return D(str(x))


def q1(x):
    return x.quantize(Q1, rounding=ROUND_HALF_UP)


def q2(x):
    return x.quantize(Q2, rounding=ROUND_HALF_UP)


# ---------- 解析 ----------

def parse_items(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        prod = str(g("product") or "").strip()
        if prod.startswith(("合计", "小计", "总计")):
            continue
        out.append({
            "row": i + 1,
            "product": prod,
            "type_raw": str(g("type") or "").strip(),
            "age_raw": g("age"),
            "sex_raw": g("sex"),
            "amount_raw": g("amount"),
            "premium_raw": g("premium"),
            "cover_raw": g("cover"),
            "pay_raw": g("pay"),
            "mild_raw": g("mild"),
            "moderate_raw": g("moderate"),
            "special_raw": g("special"),
            "death_raw": g("death"),
            "ded_raw": g("ded"),
        })
    return out


# ---------- 计算 ----------

def value_scores(typ, amount, premium, pay_years, resp):
    """返回 (每万元保额年保费, 总缴保费, 杠杆倍数, 责任覆盖分, 成本效率分, 性价比分)。"""
    if typ not in WEIGHTS or amount is None or premium is None or pay_years is None:
        return None, None, None, None, None, None
    if amount <= 0 or premium <= 0 or pay_years <= 0:
        return None, None, None, None, None, None
    per_wan = q2(premium / amount * D(10000))
    total = premium * D(pay_years)
    leverage = q2(amount / total) if total > 0 else None
    w = WEIGHTS[typ]
    coverage = D(sum(w[k] for k, yes in resp.items() if yes))
    bench = BENCH[typ]
    ratio = bench / per_wan if per_wan > 0 else D(1)
    eff = q1(D(100) * (ratio if ratio < 1 else D(1)))
    value = q1(D("0.6") * coverage + D("0.4") * eff)
    return per_wan, q2(total), leverage, coverage, eff, value


def analyze(items):
    recs = []
    problems = []

    def add(lv, row, product, typ, what, fix):
        problems.append({"lv": lv, "row": row, "product": product or "—",
                         "type": typ or "—", "what": what, "fix": fix})

    seen = {}
    for it in items:
        e = dict(it)
        e["status"] = set()
        e["type"] = norm_type(e["type_raw"])
        e["age"] = parse_int(e["age_raw"])
        e["sex"] = norm_sex(e["sex_raw"])
        e["amount"] = parse_money(e["amount_raw"])
        e["premium"] = parse_money(e["premium_raw"])
        e["cover"] = parse_int(e["cover_raw"])
        e["pay"] = parse_int(e["pay_raw"])
        e["ded"] = parse_money(e["ded_raw"])
        e["resp"] = {
            "mild": parse_yes(e["mild_raw"]),
            "moderate": parse_yes(e["moderate_raw"]),
            "special": parse_yes(e["special_raw"]),
            "death": parse_yes(e["death_raw"]),
        }
        e["band"] = age_band(e["age"]) if e["age"] is not None and 0 <= e["age"] <= 100 else ""

        if not e["product"]:
            e["status"].add("✘")
            add("✘", e["row"], e["product"], e["type_raw"], "缺产品名（这一行第一列是空的）",
                "补上产品全名；同一产品同一被保人年龄只能有一行")
        if not e["type_raw"]:
            e["status"].add("✘")
            add("✘", e["row"], e["product"], "", "缺险种",
                "填 医疗 / 重疾 / 意外 / 寿险 四类之一")
        elif e["type"] is None:
            e["status"].add("✘")
            add("✘", e["row"], e["product"], e["type_raw"], f"险种不认识：{e['type_raw']}",
                "只能填 医疗、重疾、意外、寿险；门诊、百万医疗写「医疗」，大病写「重疾」")

        # 年龄
        if e["age_raw"] in (None, "") or e["age"] is None:
            e["status"].add("✘")
            add("✘", e["row"], e["product"], e["type_raw"],
                f"被保人年龄缺失或认不出：{e['age_raw'] if e['age_raw'] not in (None, '') else '（空）'}",
                "填 0–100 的整数年龄；年龄决定分组，不能空")
        elif e["age"] < 0 or e["age"] > 100:
            e["status"].add("✘")
            add("✘", e["row"], e["product"], e["type_raw"],
                f"被保人年龄 {e['age']}，超出 0–100",
                "核对是不是把出生年份、月份写进来了；填周岁")
        elif e["age"] < 18 and e["type"] in ("寿险", "意外"):
            e["status"].add("·")
            add("·", e["row"], e["product"], e["type"],
                f"{e['age']} 岁买{e['type']}，很多产品限制被保人年龄",
                "未成年人的身故保额有监管上限，确认产品是否接受这个年龄投保")

        # 保额
        if e["amount_raw"] in (None, "") or e["amount"] is None:
            e["status"].add("✘")
            add("✘", e["row"], e["product"], e["type_raw"],
                f"保额缺失或认不出：{e['amount_raw'] if e['amount_raw'] not in (None, '') else '（空）'}",
                "填元数，也可以写「50 万」；保额为 0 算不出每万元保费")
        elif e["amount"] <= 0:
            e["status"].add("✘")
            add("✘", e["row"], e["product"], e["type_raw"],
                f"保额是 {e['amount']}，必须大于 0", "填正数；保额为负或 0 多半是填错了列")

        # 年保费
        if e["premium_raw"] in (None, "") or e["premium"] is None:
            e["status"].add("✘")
            add("✘", e["row"], e["product"], e["type_raw"],
                f"年保费缺失或认不出：{e['premium_raw'] if e['premium_raw'] not in (None, '') else '（空）'}",
                "填每年交的保费，单位元；一次交清的填总保费并在备注说明")
        elif e["premium"] <= 0:
            e["status"].add("✘")
            add("✘", e["row"], e["product"], e["type_raw"],
                f"年保费是 {e['premium']}，必须大于 0", "填正数；0 保费算不出每万元保费")

        # 缴费期
        if e["pay_raw"] in (None, "") or e["pay"] is None:
            e["status"].add("✘")
            add("✘", e["row"], e["product"], e["type_raw"],
                f"缴费期缺失或认不出：{e['pay_raw'] if e['pay_raw'] not in (None, '') else '（空）'}",
                "填缴费年数，趸交填 1；这一列算总缴保费和杠杆倍数")
        elif e["pay"] <= 0:
            e["status"].add("✘")
            add("✘", e["row"], e["product"], e["type_raw"],
                f"缴费期是 {e['pay']} 年，必须大于 0", "填 1 或正整数；趸交填 1")

        if e["cover"] is None:
            e["status"].add("⚠")
            add("⚠", e["row"], e["product"], e["type_raw"], "保障期没填",
                "填保障年数（保终身可以写 100 或写进备注）；不影响性价比分")
        elif e["cover"] <= 0:
            e["status"].add("⚠")
            add("⚠", e["row"], e["product"], e["type_raw"],
                f"保障期是 {e['cover']} 年，不像正常值", "填正整数年数")
        elif e["pay"] and e["cover"] and e["pay"] > e["cover"]:
            e["status"].add("⚠")
            add("⚠", e["row"], e["product"], e["type_raw"],
                f"缴费期 {e['pay']} 年比保障期 {e['cover']} 年还长",
                "保障期到 60 岁、缴费到 65 岁这类要核对：交完保费时已经不在保障期了")

        if not e["sex"]:
            e["status"].add("·")
            add("·", e["row"], e["product"], e["type_raw"], "性别没填",
                "补上男/女；同一产品男女费率不同，比价时按同一性别比")

        resp_vals = list(e["resp"].values())
        if not any(x is True for x in resp_vals):
            e["status"].add("⚠")
            add("⚠", e["row"], e["product"], e["type_raw"], "四项责任全无或全没填",
                "轻症 / 中症 / 特疾 / 身故责任至少填一项（有/无）；全空会让责任覆盖分记 0")
        for k, v in e["resp"].items():
            if v is None:
                add("·", e["row"], e["product"], e["type_raw"],
                    f"{RESP_CN[k]}责任没填，按「无」算",
                    f"填「有」或「无」；{RESP_CN[k]}责任的权重按险种不同")

        # 保额常见线
        if e["type"] and e["amount"] is not None and e["amount"] > 0:
            line = AMOUNT_LINE[e["type"]]
            if e["amount"] < line:
                e["status"].add("⚠")
                add("⚠", e["row"], e["product"], e["type"],
                    f"保额 {e['amount']:,.0f} 元，低于{e['type']}常见的 {line:,.0f} 元",
                    "保额不够，真出事解决不了问题；先按这个险种的常见线补足，再看性价比")

        # 同一产品同年龄重复
        if e["product"] and e["age"] is not None:
            key = (norm(e["product"]), e["age"])
            if key in seen:
                first = seen[key]
                e["status"].add("✘")
                add("✘", e["row"], e["product"], e["type_raw"],
                    f"同一产品同一被保人年龄重复：和第 {first['row']} 行（{first['product']}，"
                    f"{first['age']} 岁）重复",
                    "同一产品同年龄只留一行；不同保障方案在名称里加「A/B/2026 版」区分")
            else:
                seen[key] = e

        recs.append(e)

    # 计算
    for e in recs:
        per_wan, total, lev, cov, eff, val = value_scores(
            e["type"], e["amount"], e["premium"], e["pay"], e["resp"])
        e["per_wan"], e["total"], e["leverage"] = per_wan, total, lev
        e["coverage"], e["efficiency"], e["value"] = cov, eff, val
        e["rank"] = None
        if lev is not None and lev < 1:
            e["status"].add("⚠")
            add("⚠", e["row"], e["product"], e["type"],
                f"总缴保费 {total:,.0f} 元，超过保额 {e['amount']:,.0f} 元（杠杆 {lev} 倍）",
                "交的钱比保额还多，保障杠杆太低；核对缴费期，或者换保障期更长的产品")

    # 分组：险种 + 年龄段
    groups = {}
    for e in recs:
        if e["type"] and e["band"] and e["value"] is not None:
            groups.setdefault((e["type"], e["band"]), []).append(e)
    for (_t, _b), rows in groups.items():
        ordered = sorted(rows, key=lambda x: (-x["value"], x["per_wan"] or D(0), x["product"]))
        rank, prev, first, pos = 0, None, True, 0
        for e in ordered:
            if "✘" in e["status"]:
                continue
            pos += 1
            if first or e["value"] != prev:
                rank, prev, first = pos, e["value"], False
            e["rank"] = rank

    for e in recs:
        if not e["status"]:
            e["status"].add("正常")

    order = {"✘": 0, "⚠": 1, "·": 2}
    problems.sort(key=lambda p: (order[p["lv"]], p["row"] or 0))

    return {
        "rows": recs,
        "problems": problems,
        "groups": groups,
        "by_type": {t: [e for e in recs if e["type"] == t] for t in TYPES},
        "scored": [e for e in recs if e["value"] is not None and "✘" not in e["status"]],
    }


# ---------- 打印 ----------

def dw(s):
    import unicodedata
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


# ---------- Excel 公共 ----------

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
        "wrap": Alignment(vertical="top", wrap_text=True),
    }


def put_head(ws, row, head, st):
    from openpyxl.styles import Font
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = Font(bold=True)
        c.fill = st["head"]
        c.alignment = st["center"]
        c.border = st["box"]


def put_row(ws, row, vals, st, fill=None, numfmt=None):
    for j, v in enumerate(vals, 1):
        c = ws.cell(row, j, v)
        c.border = st["box"]
        if fill:
            c.fill = fill
        if numfmt and j in numfmt:
            c.number_format = numfmt[j]


def status_text(status):
    return "、".join(x for x in ("✘", "⚠", "·") if x in status) or "正常"


def fnum(x, nd=1):
    return None if x is None else round(float(x), nd)


def yn(v):
    return "有" if v is True else ("无" if v is False else "没填")


# ---------- 输出：对比表 ----------

def build_compare(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Font
    from openpyxl.utils import get_column_letter

    st = styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "对比表"
    head = ["序号", "产品", "险种", "被保人年龄", "年龄段", "性别", "保额", "年保费", "保障期年",
            "缴费期年", "免赔额", "每万元保额年保费", "总缴保费", "杠杆倍数",
            "轻症", "中症", "特疾", "身故", "责任覆盖分", "成本效率分", "性价比分", "分组排名", "状态"]
    ws.append([f"产品性价比对比（共 {len(res['rows'])} 行；性价比分 0–100，同险种同年龄段分组排名）"])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append([f"数据来源：{meta['file']}（工作表「{meta['sheet']}」）。"
               "分数只反映表里的保额、保费、缴费期和四项责任，不是保险建议。"])
    ws.append(head)
    put_head(ws, 3, head, st)

    for i, e in enumerate(res["rows"], 1):
        r = 3 + i
        vals = [i, e["product"], e["type"] or e["type_raw"] or "—", e["age"], e["band"],
                e["sex"] or "—", fnum(e["amount"], 2), fnum(e["premium"], 2),
                e["cover"], e["pay"], fnum(e["ded"], 2),
                fnum(e["per_wan"], 2), fnum(e["total"], 2), fnum(e["leverage"], 2),
                yn(e["resp"]["mild"]), yn(e["resp"]["moderate"]),
                yn(e["resp"]["special"]), yn(e["resp"]["death"]),
                fnum(e["coverage"]), fnum(e["efficiency"]), fnum(e["value"]),
                e["rank"], status_text(e["status"])]
        put_row(ws, r, vals, st, numfmt={7: "#,##0", 8: "#,##0.00", 11: "#,##0.00",
                                         12: "#,##0.00", 13: "#,##0.00", 14: "0.00",
                                         19: "0.0", 20: "0.0", 21: "0.0"})
        if "✘" in e["status"]:
            fill = st["red"]
        elif "⚠" in e["status"]:
            fill = st["yellow"]
        else:
            fill = None
        if fill:
            for j in range(1, len(head) + 1):
                ws.cell(r, j).fill = fill
        ws.cell(r, 2).alignment = st["wrap"]

    for j, w in enumerate([6, 22, 8, 11, 10, 7, 12, 11, 10, 10, 10, 13, 12, 10,
                           7, 7, 7, 7, 11, 11, 10, 9, 14], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C4"

    ws2 = wb.create_sheet("口径说明")
    ws2["A1"] = "这份对比怎么算的"
    ws2["A1"].font = Font(bold=True, size=12)
    notes = [
        ("每万元保额年保费", "年保费 ÷ 保额 × 10000；越低越便宜，医疗险保额高，这个数会很小"),
        ("总缴保费", "年保费 × 缴费期年；趸交（缴费期 1 年）就是年保费"),
        ("杠杆倍数", "保额 ÷ 总缴保费；小于 1 说明交的钱比保额还多"),
        ("责任覆盖分", "轻症/中症/特疾/身故各按险种权重计分：重疾 15/20/25/40，"
                    "医疗 10/10/60/20，意外 10/10/25/55，寿险 5/5/10/80"),
        ("成本效率分", "每万元保额年保费达到参考线得 100 分，是参考线的 2 倍得 50 分，"
                    "低于参考线还是 100 分。参考线：重疾 120、医疗 1、意外 3、寿险 15 元/万元·年"),
        ("性价比分", "责任覆盖分 × 0.6 + 成本效率分 × 0.4，四舍五入到 0.1"),
        ("分组排名", "按「险种 + 年龄段」分组，按性价比分从高到低；同分并列，下一名跳号"),
        ("年龄段", "0-17 / 18-40 / 41-60 / 61+，按被保人年龄归组"),
        ("✘ 行怎么办", "✘ 的行不参与排名，改好源表再重跑"),
        ("口径", "只比表里的数，不比品牌、理赔口碑、健康告知；参考线是经验值，不是市场定价"),
    ]
    for i, (k, v) in enumerate(notes, 3):
        ws2.cell(i, 1, k).font = Font(bold=True)
        ws2.cell(i, 2, v)
        ws2.cell(i, 1).border = st["box"]
        ws2.cell(i, 2).border = st["box"]
        ws2.cell(i, 2).alignment = st["wrap"]
    ws2.column_dimensions["A"].width = 18
    ws2.column_dimensions["B"].width = 90

    wb.save(str(out))
    return len(res["rows"])


# ---------- 输出：分组排名 ----------

def build_ranking(out, res):
    from openpyxl import Workbook
    from openpyxl.styles import Font
    from openpyxl.utils import get_column_letter

    st = styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "分组排名"
    head = ["险种", "年龄段", "组内排名", "产品", "性价比分", "责任覆盖分", "每万元保额年保费",
            "杠杆倍数", "被保人年龄"]
    ws.append(head)
    put_head(ws, 1, head, st)

    r = 2
    for t in TYPES:
        for b in BANDS:
            rows = res["groups"].get((t, b), [])
            if not rows:
                continue
            rows = sorted([x for x in rows if x["rank"] is not None],
                          key=lambda x: (x["rank"], x["product"]))
            for e in rows:
                put_row(ws, r, [t, b, e["rank"], e["product"], fnum(e["value"]),
                                fnum(e["coverage"]), fnum(e["per_wan"], 2),
                                fnum(e["leverage"], 2), e["age"]], st,
                        numfmt={5: "0.0", 6: "0.0", 7: "#,##0.00", 8: "0.00"})
                if e["rank"] == 1:
                    for j in range(1, len(head) + 1):
                        ws.cell(r, j).fill = st["green"]
                elif "✘" in e["status"]:
                    for j in range(1, len(head) + 1):
                        ws.cell(r, j).fill = st["red"]
                r += 1
    for j, w in enumerate([8, 10, 9, 24, 10, 12, 18, 10, 11], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A2"

    ws2 = wb.create_sheet("组汇总")
    head2 = ["险种", "年龄段", "产品数", "平均性价比分", "最高分", "最划算产品", "最低分"]
    ws2.append(head2)
    put_head(ws2, 1, head2, st)
    r = 2
    for t in TYPES:
        for b in BANDS:
            rows = [e for e in res["groups"].get((t, b), []) if e["rank"] is not None]
            if not rows:
                continue
            vals = [e["value"] for e in rows]
            avg = sum(vals) / D(len(vals))
            best = min(rows, key=lambda x: x["rank"])
            put_row(ws2, r, [t, b, len(rows), fnum(avg), fnum(max(vals)), best["product"],
                             fnum(min(vals))], st, numfmt={4: "0.0", 5: "0.0", 7: "0.0"})
            r += 1
    for j, w in enumerate([8, 10, 8, 13, 9, 24, 9], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    ws3 = wb.create_sheet("说明")
    ws3["A1"] = "分组怎么分的"
    ws3["A1"].font = Font(bold=True, size=12)
    lines = [
        "分组键：险种 + 年龄段（0-17 / 18-40 / 41-60 / 61+）。",
        "组内按性价比分从高到低；同分并列，下一名跳号；第一名标绿。",
        "✘ 行（数据错误）不进排名，也不进组汇总。",
        "组里只有 1 个产品时，它就是第 1 名；比较意义有限，多填几个再比。",
    ]
    for i, t in enumerate(lines, 3):
        ws3.cell(i, 1, t)
    ws3.column_dimensions["A"].width = 84

    wb.save(str(out))
    return sum(len(v) for v in res["groups"].values())


# ---------- 输出：汇总 ----------

def build_summary_book(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Font
    from openpyxl.utils import get_column_letter

    st = styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "总览"
    ws.append(["项目", "数值", "说明"])
    put_head(ws, 1, ["项目", "数值", "说明"], st)

    scored = res["scored"]
    best = max(scored, key=lambda e: e["value"]) if scored else None
    worst = min(scored, key=lambda e: e["value"]) if scored else None
    avg = (sum(D(e["value"]) for e in scored) / D(len(scored))) if scored else None
    overview = [
        ("产品行数", len(res["rows"]), "表里的数据行"),
        ("险种数", sum(1 for t in TYPES if res["by_type"][t]), "重疾 / 医疗 / 意外 / 寿险"),
        ("分组数", len([1 for k, v in res["groups"].items() if any(
            "✘" not in x["status"] for x in v)]), "险种 + 年龄段"),
        ("算出性价比分的", len(scored), "数据正常、数值齐全的行；✘ 行不计入"),
        ("平均性价比分", fnum(avg), "只算数据正常且有分的行"),
        ("性价比最高", best["product"] if best else "—",
         f"{fnum(best['value'])} 分（{best['type']}{best['band']}）" if best else "没有可比的"),
        ("性价比最低", worst["product"] if worst else "—",
         f"{fnum(worst['value'])} 分（{worst['type']}{worst['band']}）" if worst else "没有可比的"),
        ("保额低于常见线", sum(1 for e in res["rows"]
                          if e["type"] and e["amount"] and e["amount"] < AMOUNT_LINE[e["type"]]),
         "重疾 10 万、医疗 100 万、意外 10 万、寿险 10 万"),
        ("四项责任全无", sum(1 for e in res["rows"]
                        if not any(x is True for x in e["resp"].values())), "责任覆盖分记 0"),
        ("同一产品同年龄重复", sum(1 for p in res["problems"] if "重复" in p["what"]), "要合并成一行"),
        ("✘ 必须改", sum(1 for p in res["problems"] if p["lv"] == "✘"), "数据错或缺值"),
        ("⚠ 留意", sum(1 for p in res["problems"] if p["lv"] == "⚠"), "保额不够、责任缺失"),
        ("· 看一眼", sum(1 for p in res["problems"] if p["lv"] == "·"), "提示"),
    ]
    for i, (k, v, note) in enumerate(overview, 2):
        put_row(ws, i, [k, v, note], st)
        ws.cell(i, 1).font = Font(bold=(k in ("产品行数", "平均性价比分")))
        if k == "平均性价比分" and v is not None:
            ws.cell(i, 2).number_format = "0.0"
    for j, w in enumerate([20, 12, 54], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("按险种")
    head2 = ["险种", "产品行数", "✘ 不计入", "平均性价比分", "平均责任覆盖分", "平均每万元年保费",
             "平均杠杆倍数", "最划算产品"]
    ws2.append(head2)
    put_head(ws2, 1, head2, st)
    r = 2
    for t in TYPES:
        allrows = res["by_type"][t]
        if not allrows:
            continue
        rows = [x for x in allrows if x["value"] is not None and "✘" not in x["status"]]
        if not rows:
            put_row(ws2, r, [t, len(allrows), len(allrows), None, None, None, None, "—"], st)
            r += 1
            continue
        def mean(key):
            xs = [x[key] for x in rows if x[key] is not None]
            return (sum(xs) / D(len(xs))) if xs else None
        bestx = max(rows, key=lambda x: x["value"])
        put_row(ws2, r, [t, len(allrows), len(allrows) - len(rows), fnum(mean("value")),
                         fnum(mean("coverage")), fnum(mean("per_wan"), 2),
                         fnum(mean("leverage"), 2), bestx["product"]], st,
                numfmt={4: "0.0", 5: "0.0", 6: "#,##0.00", 7: "0.00"})
        r += 1
    for j, w in enumerate([8, 9, 9, 13, 14, 17, 12, 24], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    ws3 = wb.create_sheet("按年龄段")
    head3 = ["年龄段", "产品行数", "平均性价比分", "平均责任覆盖分", "最划算产品", "最划算分"]
    ws3.append(head3)
    put_head(ws3, 1, head3, st)
    r = 2
    for b in BANDS:
        allrows = [e for e in res["rows"] if e["band"] == b]
        if not allrows:
            continue
        rows = [x for x in allrows if x["value"] is not None and "✘" not in x["status"]]
        if not rows:
            put_row(ws3, r, [b, len(allrows), None, None, "—", None], st)
            r += 1
            continue
        def mean2(key):
            xs = [x[key] for x in rows if x[key] is not None]
            return (sum(xs) / D(len(xs))) if xs else None
        bestx = max(rows, key=lambda x: x["value"])
        put_row(ws3, r, [b, len(allrows), fnum(mean2("value")), fnum(mean2("coverage")),
                         bestx["product"], fnum(bestx["value"])],
                st, numfmt={3: "0.0", 4: "0.0", 6: "0.0"})
        r += 1
    for j, w in enumerate([10, 9, 13, 14, 24, 10], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))
    return len(res["rows"])


# ---------- 控制台小结 ----------

def print_summary(res, meta):
    scored = res["scored"]
    print(f"读表：{meta['file']}（工作表「{meta['sheet']}」），{len(res['rows'])} 行")
    print("认出列：" + "、".join(CN[r] for r in ORDER if r in meta["cols"]))
    if scored:
        avg = sum(D(e["value"]) for e in scored) / D(len(scored))
        print(f"性价比分：平均 {avg:.1f}，最高 {max(e['value'] for e in scored):.1f}，"
              f"最低 {min(e['value'] for e in scored):.1f}")

    print("\n一、性价比最高的 5 个")
    rows = []
    for e in sorted(scored, key=lambda x: (-float(x["value"]), x["product"]))[:5]:
        rows.append([e["product"], e["type"], f"{e['band']}({e['age']})",
                     fnum(e["per_wan"], 2), fnum(e["leverage"], 2),
                     fnum(e["coverage"]), fnum(e["value"]), e["rank"]])
    if rows:
        print_table(["产品", "险种", "年龄段", "每万元保费", "杠杆", "责任分", "性价比分", "组内排名"], rows)

    print("\n二、按险种")
    rows = []
    for t in TYPES:
        rs = [x for x in res["by_type"][t] if x["value"] is not None and "✘" not in x["status"]]
        if not rs:
            continue
        vals = [D(x["value"]) for x in rs]
        per = [x["per_wan"] for x in rs if x["per_wan"] is not None]
        lev = [x["leverage"] for x in rs if x["leverage"] is not None]
        rows.append([t, len(rs), fnum(sum(vals) / D(len(vals))),
                     fnum(sum(per) / D(len(per)), 2) if per else "—",
                     fnum(sum(lev) / D(len(lev)), 2) if lev else "—"])
    if rows:
        print_table(["险种", "数量", "平均性价比分", "平均每万元保费", "平均杠杆"], rows)

    print("\n三、按年龄段")
    rows = []
    for b in BANDS:
        rs = [x for x in res["rows"] if x["band"] == b and x["value"] is not None
              and "✘" not in x["status"]]
        if not rs:
            continue
        vals = [D(x["value"]) for x in rs]
        rows.append([b, len(rs), fnum(sum(vals) / D(len(vals)))])
    if rows:
        print_table(["年龄段", "数量", "平均性价比分"], rows)

    bad = sum(1 for p in res["problems"] if p["lv"] == "✘")
    warn = sum(1 for p in res["problems"] if p["lv"] == "⚠")
    info = sum(1 for p in res["problems"] if p["lv"] == "·")
    print(f"\n四、问题：✘ {bad} 条，⚠ {warn} 条，· {info} 条")
    for p in res["problems"][:8]:
        print(f"  {p['lv']} 第 {p['row']} 行 {p['product']}：{p['what']}")
    if len(res["problems"]) > 8:
        print(f"  （还有 {len(res['problems']) - 8} 条，见「风险清单」）")
    if not res["problems"]:
        print("  没发现问题。")


# ---------- 命令 ----------

def cmd_compare(a):
    f, sheet, rows, hrow, cols = load_book(a)
    items = parse_items(rows, hrow, cols)
    if not items:
        raise hk.UserError(f"「{sheet}」里只有表头，没有产品行；先跑 sample 看看表该怎么填")
    res = analyze(items)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    x1 = hk.new_path(out_dir / "对比表.xlsx")
    x2 = hk.new_path(out_dir / "分组排名.xlsx")
    x3 = hk.new_path(out_dir / "汇总.xlsx")
    meta = {"file": f.name, "sheet": sheet, "cols": cols}
    build_compare(x1, res, meta)
    build_ranking(x2, res)
    build_summary_book(x3, res, meta)

    print_summary(res, meta)
    print("\n已生成：")
    print(f"  {x1}")
    print("    对比表（逐产品指标 + 责任覆盖分/成本效率分/性价比分 + 分组排名）+ 口径说明")
    print(f"  {x2}")
    print("    分组排名（险种 + 年龄段，第一名标绿）+ 组汇总 + 说明")
    print(f"  {x3}")
    print("    总览 + 按险种 + 按年龄段")
    print("\n" + DISCLAIM)
    print("改过表之后重新跑，同名文件不覆盖，会自动加 _2。")
    return 0


def cmd_check(a):
    if not getattr(a, "file", None):
        return cmd_selftest()
    f, sheet, rows, hrow, cols = load_book(a)
    items = parse_items(rows, hrow, cols)
    if not items:
        raise hk.UserError(f"「{sheet}」里只有表头，没有产品行")
    res = analyze(items)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    x = hk.new_path(out_dir / "产品体检.xlsx")
    meta = {"file": f.name, "sheet": sheet, "cols": cols}
    build_check_book(x, res, meta)

    print(f"体检：{f.name}（工作表「{sheet}」），{len(res['rows'])} 行")
    print("认出列：" + "、".join(CN[r] for r in ORDER if r in cols))
    bad = [p for p in res["problems"] if p["lv"] == "✘"]
    warn = [p for p in res["problems"] if p["lv"] == "⚠"]
    info = [p for p in res["problems"] if p["lv"] == "·"]
    print(f"问题：✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
    for p in res["problems"][:12]:
        print(f"  {p['lv']} 第 {p['row']} 行 {p['product']}：{p['what']}")
    if len(res["problems"]) > 12:
        print(f"  （还有 {len(res['problems']) - 12} 条，见体检表）")
    if not res["problems"]:
        print("  表里的数据没发现问题，可以直接跑主命令出对比表。")
    print(f"\n已生成：{x}")
    print("  体检问题 + 统计；这份只查数据，不出性价比排名。")
    return 0


def build_check_book(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Font
    from openpyxl.utils import get_column_letter

    st = styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "体检问题"
    head = ["级别", "行号", "产品", "险种", "问题", "怎么改"]
    ws.append(head)
    put_head(ws, 1, head, st)
    for i, p in enumerate(res["problems"], 2):
        put_row(ws, i, [p["lv"], p["row"] or "", p["product"], p["type"], p["what"], p["fix"]], st)
        fill = st["red"] if p["lv"] == "✘" else (st["yellow"] if p["lv"] == "⚠" else None)
        if fill:
            for j in range(1, len(head) + 1):
                ws.cell(i, j).fill = fill
        ws.cell(i, 5).alignment = st["wrap"]
        ws.cell(i, 6).alignment = st["wrap"]
    for j, w in enumerate([6, 7, 22, 8, 50, 62], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A2"

    ws2 = wb.create_sheet("统计")
    ws2.append(["级别", "条数", "说明"])
    put_head(ws2, 1, ["级别", "条数", "说明"], st)
    lv_desc = {"✘": "必须改：算不出分或者数据是错的", "⚠": "留意：保额不够或责任缺",
               "·": "看一眼：不影响合计"}
    for i, lv in enumerate(("✘", "⚠", "·"), 2):
        n = sum(1 for p in res["problems"] if p["lv"] == lv)
        put_row(ws2, i, [lv, n, lv_desc[lv]], st)
    put_row(ws2, 5, ["合计", len(res["problems"]), "行号是原表里的行号，从 1 数"], st)
    for j in range(1, 4):
        ws2.cell(5, j).font = Font(bold=True)
        ws2.cell(5, j).fill = st["green"]
    for j, w in enumerate([8, 8, 50], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))
    return len(res["problems"])


# ---------- 内置例子自检 ----------

def _mk(row, product, typ, age, amount, premium, cover=30, pay=20,
        mild="无", moderate="无", special="无", death="有",
        sex="男", ded=0):
    return {"row": row, "product": product, "type_raw": typ, "age_raw": age,
            "sex_raw": sex, "amount_raw": amount, "premium_raw": premium,
            "cover_raw": cover, "pay_raw": pay, "mild_raw": mild, "moderate_raw": moderate,
            "special_raw": special, "death_raw": death, "ded_raw": ded}


def cmd_selftest():
    print("内置例子自检（保险产品性价比对比）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    print("\n例子 1：重疾 50 万、年保费 5000、缴 20 年、四项责任全有")
    res = analyze([_mk(2, "重疾A", "重疾", 30, 500000, 5000, mild="有", moderate="有",
                       special="有", death="有")])
    e = res["rows"][0]
    ok(e["per_wan"] == D("100.00"), f"每万元保费 = 5000÷500000×10000 = {e['per_wan']}（应 100.00）")
    ok(e["total"] == D("100000.00"), f"总缴保费 = 5000×20 = {e['total']}（应 100000.00）")
    ok(e["leverage"] == D("5.00"), f"杠杆 = 500000÷100000 = {e['leverage']}（应 5.00）")
    ok(e["coverage"] == D(100), f"责任覆盖分 15+20+25+40 = {e['coverage']}（应 100）")
    ok(e["efficiency"] == D("100.0"), f"每万元 100 ≤ 参考线 120 → 成本效率分 {e['efficiency']}（应 100.0）")
    ok(e["value"] == D("100.0"), f"性价比分 = 100×0.6 + 100×0.4 = {e['value']}（应 100.0）")

    print("\n例子 2：医疗险 100 万、年保费 400、只保特疾")
    res = analyze([_mk(2, "医疗A", "医疗", 35, 1000000, 400, cover=1, pay=1,
                       mild="无", moderate="无", special="有", death="无")])
    e = res["rows"][0]
    ok(e["per_wan"] == D("4.00"), f"每万元保费 = 400÷1000000×10000 = {e['per_wan']}（应 4.00）")
    ok(e["coverage"] == D(60), f"医疗权重 特疾 60 → 责任覆盖分 {e['coverage']}（应 60）")
    ok(e["efficiency"] == D("25.0"), f"参考线 1÷4.00=0.25 → 成本效率分 {e['efficiency']}（应 25.0）")
    ok(e["value"] == D("46.0"), f"性价比分 = 60×0.6 + 25×0.4 = {e['value']}（应 46.0）")
    ok(e["band"] == "18-40", f"35 岁归到 {e['band']}（应 18-40）")

    print("\n例子 3：寿险 100 万、年保费 1500、缴 20 年、只有身故")
    res = analyze([_mk(2, "寿险A", "寿险", 30, 1000000, 1500, mild="无", moderate="无",
                       special="无", death="有")])
    e = res["rows"][0]
    ok(e["coverage"] == D(80), f"寿险权重 身故 80 → 责任覆盖分 {e['coverage']}（应 80）")
    ok(e["value"] == D("88.0"), f"性价比分 = 80×0.6 + 100×0.4 = {e['value']}（应 88.0）")
    ok(e["leverage"] == D("33.33"), f"杠杆 = 1000000÷30000 = {e['leverage']}（应 33.33）")

    print("\n例子 4：年龄段边界")
    bands = [age_band(x) for x in (0, 17, 18, 40, 41, 60, 61, 100)]
    ok(bands == ["0-17", "0-17", "18-40", "18-40", "41-60", "41-60", "61+", "61+"],
       f"0/17/18/40/41/60/61/100 → {'、'.join(bands)}")

    print("\n例子 5：分组排名（同险种同年龄段）")
    res = analyze([
        _mk(2, "重疾A", "重疾", 30, 500000, 5000, mild="有", moderate="有", special="有", death="有"),
        _mk(3, "重疾B", "重疾", 35, 500000, 7000, mild="有", moderate="无", special="有", death="无"),
        _mk(4, "重疾C", "重疾", 32, 500000, 7000, mild="有", moderate="无", special="有", death="无"),
    ])
    a, b, c = res["rows"]
    ok(a["rank"] == 1, f"重疾A 100.0 分 → 第 {a['rank']} 名（应 1）")
    ok(b["rank"] == 2 and c["rank"] == 2, f"重疾B/C 同分 → {b['rank']}、{c['rank']}（应并列 2）")
    ok(b["value"] == c["value"], f"同保额同保费同责任 → 同分 {b['value']}")

    print("\n例子 6：数据错的行")
    res = analyze([
        _mk(2, "零保额", "重疾", 30, 0, 5000),
        _mk(3, "零保费", "医疗", 30, 1000000, 0, cover=1, pay=1),
        _mk(4, "年龄超", "寿险", 101, 1000000, 1500),
        _mk(5, "年龄负", "寿险", -1, 1000000, 1500),
        _mk(6, "保额低", "重疾", 35, 50000, 800, mild="有", moderate="有", special="有", death="有"),
        _mk(7, "无责任", "意外", 20, 500000, 150, cover=1, pay=1,
            mild="无", moderate="无", special="无", death="无"),
        _mk(8, "重复", "重疾", 30, 500000, 5000, mild="有", moderate="有", special="有", death="有"),
        _mk(9, "重复", "重疾", 30, 500000, 5000, mild="有", moderate="有", special="有", death="有"),
    ])
    ws_ = [p["what"] for p in res["problems"]]
    ok(any("保额是 0" in w for w in ws_), "保额 0 → ✘")
    ok(any("年保费是 0" in w for w in ws_), "年保费 0 → ✘")
    ok(any("年龄 101" in w for w in ws_), "年龄 101 → ✘")
    ok(any("年龄 -1" in w for w in ws_), "年龄 −1 → ✘")
    ok(any("低于重疾常见的" in w for w in ws_), "重疾保额 5 万 < 10 万 → ⚠ 提示")
    ok(any("四项责任全无" in w for w in ws_), "四项责任全无 → ⚠")
    ok(any("同一产品同一被保人年龄重复" in w and "第 8 行" in w for w in ws_),
       "同产品同年龄第二条 → ✘，指到第 8 行")
    ok(res["rows"][0]["value"] is None, "保额 0 算不出性价比分")

    print("\n例子 7：杠杆小于 1")
    res = analyze([_mk(2, "倒挂", "寿险", 30, 100000, 8000, cover=10, pay=20,
                       mild="无", moderate="无", special="无", death="有")])
    e = res["rows"][0]
    ok(e["value"] is None or e["leverage"] < 1, f"总缴 16 万 > 保额 10 万 → 杠杆 {e['leverage']}")
    ok(any("杠杆" in p["what"] and p["lv"] == "⚠" for p in res["problems"]),
       "杠杆 < 1 → ⚠")

    print("\n例子 8：单位与责任写法")
    ok(parse_money("50万") == D(500000) and parse_money("1.5万") == D(15000),
       "「50 万」「1.5 万」认成 500000 / 15000")
    ok(parse_yes("有") is True and parse_yes("无") is False
       and parse_yes("不含") is False and parse_yes("含身故") is True
       and parse_yes("50万") is True, "有/无/不含/含身故/50 万 都认")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：每万元保费、总缴保费、杠杆、责任覆盖分、成本效率分、性价比分、"
          "年龄段、分组排名、保额线、责任全无、重复、杠杆倒挂、单位写法都对。")
    return 0


# ---------- 示例 ----------

SAMPLE_ROWS = [
    # (产品, 险种, 年龄, 性别, 保额, 年保费, 保障期年, 缴费期年, 轻症, 中症, 特疾, 身故, 免赔额)
    ("康健重疾 A", "重疾", 30, "男", 500000, 5200, 30, 20, "有", "有", "有", "有", 0),
    ("康健重疾 B", "重疾", 30, "女", 500000, 6800, 30, 20, "有", "无", "有", "无", 0),
    ("少儿重疾 C", "重疾", 10, "男", 300000, 1800, 30, 10, "有", "有", "有", "有", 0),
    ("百万医疗 A", "医疗", 35, "男", 1000000, 400, 1, 1, "无", "无", "有", "无", 10000),
    ("百万医疗 B", "医疗", 35, "女", 2000000, 900, 1, 1, "有", "无", "有", "有", 10000),
    ("住院医疗 C", "医疗", 50, "男", 1000000, 1200, 1, 1, "无", "无", "无", "无", 0),
    ("畅行意外", "意外", 40, "男", 500000, 150, 1, 1, "无", "无", "有", "有", 0),
    ("全年意外", "意外", 40, "女", 1000000, 300, 1, 1, "无", "无", "有", "有", 0),
    ("出行意外卡", "意外", 25, "男", 100000, 60, 1, 1, "无", "无", "无", "有", 0),
    ("定期寿险 A", "寿险", 30, "男", 1000000, 1500, 20, 20, "无", "无", "无", "有", 0),
    ("定期寿险 B", "寿险", 45, "男", 500000, 2400, 20, 20, "无", "无", "无", "有", 0),
    ("终身寿险 C", "寿险", 60, "女", 300000, 12000, 30, 10, "无", "无", "无", "有", 0),
    ("康健重疾 A", "重疾", 30, "男", 500000, 5200, 30, 20, "有", "有", "有", "有", 0),
    ("低保障重疾 D", "重疾", 35, "男", 50000, 800, 30, 20, "有", "有", "有", "有", 0),
    ("未来寿险 E", "寿险", 101, "女", 500000, 2000, 20, 20, "无", "无", "无", "有", 0),
    ("零保费医疗 F", "医疗", 30, "男", 500000, 0, 1, 1, "有", "无", "有", "无", 0),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "产品清单.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "产品清单.xlsx"
    out = hk.new_path(out)

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    wb = Workbook()
    ws = wb.active
    ws.title = "产品清单"
    ws["A1"] = "产品清单（示例，产品名和数据都是编的，不是真实产品）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["产品", "险种", "被保人年龄", "性别", "保额", "年保费", "保障期年", "缴费期年",
            "轻症责任", "中症责任", "特疾责任", "身故责任", "免赔额"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(SAMPLE_ROWS, 4):
        for j, v in enumerate(r, 1):
            ws.cell(i, j, v)
    for j, w in enumerate([22, 8, 11, 7, 12, 11, 10, 10, 10, 10, 10, 10, 10], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("说明")
    ws2["A1"] = "这份示例故意留了这些情况"
    ws2["A1"].font = Font(bold=True, size=12)
    lines = [
        "16 行，四个险种都有，覆盖 0-17 / 18-40 / 41-60 / 61+ 四个年龄段。",
        "第 16 行：康健重疾 A 30 岁和第 4 行重复 → ✘ 同一产品同年龄重复。",
        "第 17 行：重疾保额 5 万，低于 10 万常见线 → ⚠ 提示。",
        "第 18 行：年龄 101，超出 0–100 → ✘。",
        "第 19 行：年保费 0 → ✘，算不出每万元保费。",
        "住院医疗 C 四项责任全无 → ⚠，责任覆盖分记 0。",
        "百万医疗 A/B 保额 100 万/200 万，每万元保费很小，成本效率分对照参考线看。",
        "跑 compare 产品清单.xlsx 看三份表；先跑 check 产品清单.xlsx 只查数据。",
    ]
    for i, t in enumerate(lines, 3):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 86

    wb.save(str(out))
    print(f"已存：{out}（产品清单 16 行 + 说明）")
    print("故意留的：同产品同年龄重复 1、保额低于常见线 1、年龄越界 1、年保费为 0 1、"
          "四项责任全无 1。")
    print("\n接着跑：compare 产品清单.xlsx　（出对比表、分组排名、汇总）")
    print("　　　　check 产品清单.xlsx　　（只体检，出一份体检表）")
    print("　　　　check　　　　　　　　　（内置例子自检）")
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
    p = argparse.ArgumentParser(prog="cp.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("compare", help="出对比表、分组排名、汇总三份 Excel")
    c.add_argument("file", help="产品清单（xlsx/csv）")
    c.add_argument("--sheet", help="产品清单在 Excel 的第几张表")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="带文件=体检并出表；不带=内置例子自检")
    c.add_argument("file", nargs="?", help="产品清单；不给就跑内置例子")
    c.add_argument("--sheet", help="产品清单在 Excel 的第几张表")
    c.add_argument("--out-dir", help="体检表输出到哪个目录（默认当前目录）")

    c = s.add_parser("sample", help="造示例：16 行产品清单，含故意写错的行")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    return hk.run(p, {"compare": cmd_compare, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
