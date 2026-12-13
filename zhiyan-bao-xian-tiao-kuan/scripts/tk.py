"""保险条款比对：读条款要点表（产品、险种、等待期天、免赔额、赔付比例%、除外责任条数、
续保条件、医院范围、观察期天、年保费），按险种核对等待期上限（医疗 30 / 重疾 90 / 意外 0）、
免赔额档（0 / 100 / 500 / 1 万）、赔付比例下限（医疗 80% / 重疾 100%）、除外责任条数是否超过
同险种中位数的 1.5 倍、医院范围限制、医疗险续保条款，算条款宽松度分（0–100）并分组排名。
查天数为负、比例超过 100%、险种不认识、产品重名、数值缺失。
出条款对比表、风险清单、汇总三份 Excel。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

D = Decimal
Q1 = D("0.1")
Q2 = D("0.01")

TYPES = ("医疗", "重疾", "意外", "寿险")
WAIT_LIMIT = {"医疗": 30, "重疾": 90, "意外": 0}       # 寿险没有统一上限，只看数值
PAY_FLOOR = {"医疗": 80, "重疾": 100}

SCORE_WAIT_DAYS = D(180)      # 等待期 0 天得满分，180 天及以上得 0 分
SCORE_DED_CAP = D(10000)      # 免赔额 0 得满分，1 万及以上得 0 分
SCORE_EX_CAP = D(20)          # 除外责任 0 条得满分，20 条及以上得 0 分
SCORE_WAIT = D(30)
SCORE_DED = D(25)
SCORE_PAY = D(25)
SCORE_EX = D(20)

DED_TIERS = [(D(0), "0 档"), (D(100), "100 档"), (D(500), "500 档"), (D(10000), "1 万 档")]

DISCLAIM = ("条款比对只看表里填的这几项指标，不是保险建议、不评价具体产品；"
            "等待期、免赔额、赔付比例、除外责任一律以合同条款和最新条款版本为准。")

# ---------- 表头 ----------

COLS = {
    "product": ("产品", "产品名称", "产品名", "产品简称", "计划名称", "方案名称", "保险产品"),
    "type": ("险种", "险种类型", "产品类型", "类别", "险别", "类型", "保障类型"),
    "wait": ("等待期天", "等待期(天)", "等待期（天）", "等待期", "等待天数", "观察等待期"),
    "ded": ("免赔额", "免赔", "免赔额元", "免赔金额", "起赔额", "绝对免赔额"),
    "pay": ("赔付比例%", "赔付比例", "赔付比例(%)", "赔付比例（%）", "报销比例%", "报销比例",
            "赔付率", "报销比例(%)"),
    "excl": ("除外责任条数", "除外责任", "除外条数", "免责条数", "免责条款条数", "除外条款数"),
    "renew": ("续保条件", "续保", "续保条款", "是否保证续保", "续保规则", "续保要求"),
    "hosp": ("医院范围", "医院限制", "就诊医院", "就医医院", "医院要求", "定点医院"),
    "obs": ("观察期天", "观察期(天)", "观察期（天）", "观察期", "观察天数"),
    "prem": ("年保费", "保费", "年缴保费", "年交保费", "保费元", "首年保费"),
}
ORDER = ["product", "type", "wait", "ded", "pay", "excl", "renew", "hosp", "obs", "prem"]
CN = {"product": "产品", "type": "险种", "wait": "等待期天", "ded": "免赔额", "pay": "赔付比例%",
      "excl": "除外责任条数", "renew": "续保条件", "hosp": "医院范围", "obs": "观察期天",
      "prem": "年保费"}
REQUIRED = ("product", "type", "wait", "ded", "pay", "excl")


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
    if "product" not in cols or "type" not in cols:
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
        elif "条款要点" in wb.sheetnames:
            names = ["条款要点"]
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
            raise hk.UserError("没找到条款要点表：表头里至少要有「产品」和「险种」两列")
        name, rows = best[1]
    hrow, cols, sc = find_header(rows)
    if hrow is None:
        raise hk.UserError(f"「{name}」里没找到条款表头：需要「产品」「险种」「等待期天」「免赔额」"
                           "「赔付比例」「除外责任条数」，表头放在前几行，别合并单元格")
    missing = [CN[r] for r in REQUIRED if r not in cols]
    if missing:
        raise hk.UserError(f"「{name}」缺这几列：{'、'.join(missing)}；"
                           "表头照「产品 / 险种 / 等待期天 / 免赔额 / 赔付比例% / 除外责任条数」写，"
                           "先跑 sample 看一眼")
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
    m = re.fullmatch(r"([+-]?\d+)\s*天?", s)
    if m:
        return int(m.group(1))
    m = re.search(r"([+-]?\d+)\s*天", s)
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


def parse_pct(v):
    """80 / 80% / 0.8 都认成 80%；<=1 的小数按比例算（0.8 = 80%，1 = 100%）。"""
    if v is None or isinstance(v, bool):
        return None
    s = str(v).strip().replace("％", "%").replace(",", "")
    has_pct = "%" in s
    m = re.search(r"([+-]?\d+(?:\.\d+)?)", s)
    if not m:
        return None
    x = D(m.group(1))
    if not has_pct and D(0) < x <= D(1):
        x *= 100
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
    if "寿险" in s or "定期寿" in s or "终身寿" in s or "寿险" in s:
        return "寿险"
    return None


def norm_hospital(v):
    s = norm(v)
    if not s:
        return ""
    if "不限" in s or "不限制" in s or "无限制" in s or "无要求" in s:
        return "不限"
    if "三甲" in s or "三级甲等" in s:
        return "三甲"
    if "二级" in s or "二甲" in s:
        return "二级及以上"
    return "其他"


def ded_tier(x):
    if x is None:
        return ""
    if x <= D(0):
        return "0 档"
    for cap, name in DED_TIERS[1:]:
        if x <= cap:
            return name
    return "超 1 万"


def dec(x):
    return D(str(x))


def q1(x):
    return x.quantize(Q1, rounding=ROUND_HALF_UP)


def q2(x):
    return x.quantize(Q2, rounding=ROUND_HALF_UP)


def clamp01(x):
    return D(0) if x < 0 else (D(1) if x > 1 else x)


def median(xs):
    xs = sorted(x for x in xs if x is not None)
    n = len(xs)
    if n == 0:
        return None
    if n % 2:
        return D(xs[n // 2])
    return (D(xs[n // 2 - 1]) + D(xs[n // 2])) / D(2)


def score_parts(wait, ded, pay, ex):
    """宽松度分 0–100：等待期 30、免赔额 25、赔付比例 25、除外责任 20。"""
    if None in (wait, ded, pay, ex):
        return None, None, None, None, None
    w = min(max(D(wait), D(0)), SCORE_WAIT_DAYS)
    d = min(max(D(ded), D(0)), SCORE_DED_CAP)
    p = min(max(D(pay), D(0)), D(100))
    x = min(max(D(ex), D(0)), SCORE_EX_CAP)
    s_wait = q1(SCORE_WAIT * clamp01(D(1) - w / SCORE_WAIT_DAYS))
    s_ded = q1(SCORE_DED * clamp01(D(1) - d / SCORE_DED_CAP))
    s_pay = q1(SCORE_PAY * clamp01(p / D(100)))
    s_ex = q1(SCORE_EX * clamp01(D(1) - x / SCORE_EX_CAP))
    return s_wait, s_ded, s_pay, s_ex, q1(s_wait + s_ded + s_pay + s_ex)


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
            "wait_raw": g("wait"),
            "ded_raw": g("ded"),
            "pay_raw": g("pay"),
            "excl_raw": g("excl"),
            "renew": str(g("renew") or "").strip(),
            "hosp_raw": str(g("hosp") or "").strip(),
            "obs_raw": g("obs"),
            "prem_raw": g("prem"),
        })
    return out


# ---------- 计算 ----------

def analyze(items):
    recs = []
    problems = []

    def add(lv, row, product, typ, what, fix):
        problems.append({"lv": lv, "row": row, "product": product or "—",
                         "type": typ or "—", "what": what, "fix": fix})

    seen_product = {}
    for it in items:
        e = dict(it)
        e["status"] = set()
        e["type"] = norm_type(e["type_raw"])
        e["wait"] = parse_int(e["wait_raw"])
        e["ded"] = parse_money(e["ded_raw"])
        e["pay"] = parse_pct(e["pay_raw"])
        e["excl"] = parse_int(e["excl_raw"])
        e["obs"] = parse_int(e["obs_raw"])
        e["prem"] = parse_money(e["prem_raw"])
        e["hosp"] = norm_hospital(e["hosp_raw"])
        e["tier"] = ded_tier(e["ded"])
        e["wait_limit"] = WAIT_LIMIT.get(e["type"]) if e["type"] else None
        e["pay_floor"] = PAY_FLOOR.get(e["type"]) if e["type"] else None
        e["over_wait"] = None
        e["under_pay"] = None
        e["ex_abnormal"] = False

        if not e["product"]:
            e["status"].add("✘")
            add("✘", e["row"], e["product"], e["type_raw"],
                "缺产品名（这一行第一列是空的）",
                "补上产品全名：同一产品要能唯一认出来，重名会被当成重复行")
        if not e["type_raw"]:
            e["status"].add("✘")
            add("✘", e["row"], e["product"], "",
                "缺险种", "填 医疗 / 重疾 / 意外 / 寿险 四类之一")
        elif e["type"] is None:
            e["status"].add("✘")
            add("✘", e["row"], e["product"], e["type_raw"],
                f"险种不认识：{e['type_raw']}",
                "只能填 医疗、重疾、意外、寿险；门诊、百万医疗写「医疗」，大病写「重疾」")

        # 数值
        if e["wait_raw"] in (None, "") or e["wait"] is None:
            e["status"].add("✘")
            add("✘", e["row"], e["product"], e["type_raw"],
                f"等待期天缺失或认不出：{e['wait_raw'] if e['wait_raw'] not in (None, '') else '（空）'}",
                "填整数天数，比如 30；没有等待期的填 0，别留空")
        elif e["wait"] < 0:
            e["status"].add("✘")
            add("✘", e["row"], e["product"], e["type_raw"],
                f"等待期是 {e['wait']} 天，不能为负",
                "填 0 或正整数；负数多半是减反了或者多写了个负号")

        if e["ded_raw"] in (None, "") or e["ded"] is None:
            e["status"].add("✘")
            add("✘", e["row"], e["product"], e["type_raw"],
                f"免赔额缺失或认不出：{e['ded_raw'] if e['ded_raw'] not in (None, '') else '（空）'}",
                "填元数或写「1 万」；没有免赔额的填 0")
        elif e["ded"] < 0:
            e["status"].add("✘")
            add("✘", e["row"], e["product"], e["type_raw"],
                f"免赔额是 {e['ded']}，不能为负", "填 0 或正数")

        if e["pay_raw"] in (None, "") or e["pay"] is None:
            e["status"].add("✘")
            add("✘", e["row"], e["product"], e["type_raw"],
                f"赔付比例缺失或认不出：{e['pay_raw'] if e['pay_raw'] not in (None, '') else '（空）'}",
                "填百分数，比如 100 或 100%；0.8 也会按 80% 算")
        elif e["pay"] > 100:
            e["status"].add("✘")
            add("✘", e["row"], e["product"], e["type_raw"],
                f"赔付比例 {e['pay']}% 超过 100%",
                "改成不超过 100 的百分数；分红、返还之类不算赔付比例，别加进去")
        elif e["pay"] < 0:
            e["status"].add("✘")
            add("✘", e["row"], e["product"], e["type_raw"],
                f"赔付比例是 {e['pay']}%，不能为负", "填 0–100 的百分数")

        if e["excl_raw"] in (None, "") or e["excl"] is None:
            e["status"].add("✘")
            add("✘", e["row"], e["product"], e["type_raw"],
                f"除外责任条数缺失或认不出：{e['excl_raw'] if e['excl_raw'] not in (None, '') else '（空）'}",
                "数一下条款里「责任免除」列的条数，填整数；一条都没有填 0")
        elif e["excl"] < 0:
            e["status"].add("✘")
            add("✘", e["row"], e["product"], e["type_raw"],
                f"除外责任条数是 {e['excl']}，不能为负", "填 0 或正整数")

        if e["obs"] is not None and e["obs"] < 0:
            e["status"].add("✘")
            add("✘", e["row"], e["product"], e["type_raw"],
                f"观察期是 {e['obs']} 天，不能为负", "填 0 或正整数")

        if e["prem"] is None:
            e["status"].add("⚠")
            add("⚠", e["row"], e["product"], e["type_raw"], "年保费没填",
                "补上年保费，方便把条款宽松度和价格放在一起看；不填不影响宽松度分")
        elif e["prem"] < 0:
            e["status"].add("⚠")
            add("⚠", e["row"], e["product"], e["type_raw"],
                f"年保费是 {e['prem']}，不能为负", "填 0 或正数")

        key = norm(e["product"])
        if e["product"]:
            if key in seen_product:
                first = seen_product[key]
                e["status"].add("✘")
                add("✘", e["row"], e["product"], e["type_raw"],
                    f"产品重名：和第 {first['row']} 行同名（{first['product']}）",
                    "一个产品只留一行；同一产品的不同计划，在名称里加「A/B/2026 版」区分")
            else:
                seen_product[key] = e

        recs.append(e)

    # 同险种中位数（只用数值正常的行）
    by_type = {}
    for e in recs:
        if e["type"]:
            by_type.setdefault(e["type"], []).append(e)
    med_ex = {t: median([x["excl"] for x in rows
                         if x["excl"] is not None and "✘" not in x["status"]])
              for t, rows in by_type.items()}
    med_ded = {t: median([x["ded"] for x in rows
                          if x["ded"] is not None and "✘" not in x["status"]])
               for t, rows in by_type.items()}

    # 逐行判指标
    for e in recs:
        t = e["type"]
        if t and e["wait"] is not None and e["wait"] >= 0:
            lim = WAIT_LIMIT.get(t)
            if lim is not None:
                e["over_wait"] = e["wait"] > lim
                if e["over_wait"]:
                    e["status"].add("⚠")
                    add("⚠", e["row"], e["product"], t,
                        f"等待期 {e['wait']} 天，超过{t}险常见的 {lim} 天",
                        f"{t}险等待期一般不超过 {lim} 天；超了就是这段时间出险不赔，"
                        "要么换产品，要么把这笔风险单独留出来")
        if t and e["pay"] is not None and e["pay"] >= 0:
            floor = PAY_FLOOR.get(t)
            if floor is not None:
                e["under_pay"] = e["pay"] < floor
                if e["under_pay"]:
                    e["status"].add("⚠")
                    add("⚠", e["row"], e["product"], t,
                        f"赔付比例 {e['pay']}%，低于{t}险常见的 {floor}%",
                        f"赔付比例低于 {floor}% 意味着自己要承担更多；"
                        "确认是不是有社保/无社保两套比例，表里填的是哪一套")
        if t and e["excl"] is not None and e["excl"] >= 0:
            m = med_ex.get(t)
            e["ex_median"] = m
            if m and m > 0 and D(e["excl"]) > m * D("1.5"):
                e["ex_abnormal"] = True
                e["status"].add("⚠")
                add("⚠", e["row"], e["product"], t,
                    f"除外责任 {e['excl']} 条，超过同险种中位数 {m:g} 条的 1.5 倍",
                    "逐条读责任免除：常见的高发疾病、既往症、特定治疗方式被排除，"
                    "实际保障会打折扣；把高发的那几条挑出来单独问")
        else:
            e["ex_median"] = None

        if t == "医疗":
            if not e["renew"]:
                e["status"].add("⚠")
                add("⚠", e["row"], e["product"], t, "续保条款缺失",
                    "补上续保条件：保证续保几年、续保要不要重新健康告知、停售怎么办；"
                    "医疗险最怕今年赔了明年不给续")
            elif "不保证" in norm(e["renew"]) or "非保证" in norm(e["renew"]):
                e["status"].add("·")
                add("·", e["row"], e["product"], t,
                    f"续保条件写的是「{e['renew']}」",
                    "不保证续保的产品，停售或理赔后可能续不上；预算够优先选保证续保的")
            if e["ded"] is not None and e["ded"] > D(10000):
                e["status"].add("⚠")
                add("⚠", e["row"], e["product"], t,
                    f"免赔额 {e['ded']:,.0f} 元，超过 1 万",
                    "小额住院基本全自付；确认是不是「1 万免赔 + 社保报销后」的口径")
        if e["hosp"] == "三甲":
            e["status"].add("⚠")
            add("⚠", e["row"], e["product"], t, "医院范围只限三甲",
                "三甲之外（二级医院、私立、特需）不报；家里常去的医院不在三甲就换产品")
        elif not e["hosp"]:
            e["status"].add("⚠")
            add("⚠", e["row"], e["product"], t, "医院范围没填",
                "填「不限 / 二级及以上 / 三甲」；这一列决定去哪家医院能报")
        elif e["hosp"] == "其他":
            e["status"].add("·")
            add("·", e["row"], e["product"], t,
                f"医院范围写法认不全：{e['hosp_raw']}",
                "尽量写「不限 / 二级及以上 / 三甲」，特殊约定写进备注")
        if e["obs"] is not None and e["obs"] > 180:
            e["status"].add("·")
            add("·", e["row"], e["product"], t,
                f"观察期 {e['obs']} 天，超过 180 天",
                "观察期太长，头半年出险不赔；确认是不是和等待期重复计了")

    # 打分
    for e in recs:
        s_wait, s_ded, s_pay, s_ex, total = score_parts(
            e["wait"], e["ded"], e["pay"], e["excl"])
        e["s_wait"], e["s_ded"], e["s_pay"], e["s_ex"] = s_wait, s_ded, s_pay, s_ex
        e["score"] = total
        e["rank"] = None

    # 分组排名：✘ 的行数据本身有问题，不进排名
    for t, rows in by_type.items():
        ordered = sorted(rows, key=lambda x: (x["score"] is None, -(x["score"] or D(0)),
                                              x["product"]))
        rank, prev, first, pos = 0, None, True, 0
        for e in ordered:
            if e["score"] is None or "✘" in e["status"]:
                continue
            pos += 1
            if first or e["score"] != prev:
                rank, prev, first = pos, e["score"], False
            e["rank"] = rank

    for e in recs:
        if not e["status"]:
            e["status"].add("正常")

    order = {"✘": 0, "⚠": 1, "·": 2}
    problems.sort(key=lambda p: (order[p["lv"]], p["row"] or 0))

    return {
        "rows": recs,
        "problems": problems,
        "types": {t: len(rows) for t, rows in by_type.items()},
        "by_type": by_type,
        "med_ex": med_ex,
        "med_ded": med_ded,
        "scored": [e for e in recs if e["score"] is not None and "✘" not in e["status"]],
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


def put_row(ws, row, vals, st, fill=None, wrap_cols=(), numfmt=None):
    from openpyxl.styles import Font
    for j, v in enumerate(vals, 1):
        c = ws.cell(row, j, v)
        c.border = st["box"]
        if j in wrap_cols:
            c.alignment = st["wrap"]
        if fill:
            c.fill = fill
        if numfmt and j in numfmt:
            c.number_format = numfmt[j]
    return row


def status_text(status):
    return "、".join(x for x in ("✘", "⚠", "·") if x in status) or "正常"


def fnum(x, nd=1):
    return None if x is None else round(float(x), nd)


# ---------- 输出：条款对比表 ----------

def build_compare(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Font
    from openpyxl.utils import get_column_letter

    st = styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "条款对比"
    head = ["序号", "产品", "险种", "等待期天", "等待期上限", "等待期判断", "免赔额", "免赔档",
            "赔付比例%", "赔付下限%", "比例判断", "除外责任条数", "同险种除外中位数", "除外判断",
            "医院范围", "续保条件", "观察期天", "年保费",
            "等待期分", "免赔额分", "比例分", "除外分", "宽松度分", "分组排名", "状态"]
    ws.append([f"条款对比表（共 {len(res['rows'])} 个产品；宽松度分越高条款越宽松，满分 100）"])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append([f"数据来源：{meta['file']}（工作表「{meta['sheet']}」）。"
               "分数只反映表里这几项指标，不是保险建议。"])
    ws.append(head)
    put_head(ws, 3, head, st)

    for i, e in enumerate(res["rows"], 1):
        r = 3 + i
        if e["over_wait"] is False:
            wjudge = "未超"
        elif e["over_wait"] is True:
            wjudge = "超上限"
        else:
            wjudge = "—"
        if e["under_pay"] is False:
            pjudge = "达标"
        elif e["under_pay"] is True:
            pjudge = "低于下限"
        else:
            pjudge = "—"
        if e["excl"] is None:
            ejudge = "—"
        elif e["ex_abnormal"]:
            ejudge = "异常多"
        elif e["ex_median"]:
            ejudge = "正常"
        else:
            ejudge = "—"
        vals = [
            i, e["product"], e["type"] or e["type_raw"] or "—",
            e["wait"], e["wait_limit"], wjudge,
            fnum(e["ded"], 2), e["tier"],
            fnum(e["pay"], 1), e["pay_floor"], pjudge,
            e["excl"], fnum(e["ex_median"], 1), ejudge,
            e["hosp"] or "—", e["renew"] or "—", e["obs"], fnum(e["prem"], 2),
            fnum(e["s_wait"]), fnum(e["s_ded"]), fnum(e["s_pay"]), fnum(e["s_ex"]),
            fnum(e["score"]), e["rank"], status_text(e["status"]),
        ]
        put_row(ws, r, vals, st, numfmt={7: "#,##0.00", 18: "#,##0.00", 19: "0.0", 20: "0.0",
                                         21: "0.0", 22: "0.0", 23: "0.0"})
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

    for j, w in enumerate([6, 22, 8, 9, 10, 10, 11, 9, 10, 9, 11, 11, 13, 10,
                           12, 16, 9, 11, 9, 9, 8, 8, 9, 8, 14], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C4"

    # 按险种
    ws2 = wb.create_sheet("按险种")
    head2 = ["险种", "产品数", "✘ 不计入", "平均等待期天", "等待期上限", "平均免赔额", "免赔额中位数",
             "平均赔付比例%", "平均除外条数", "除外中位数", "平均宽松度分", "最高分", "最低分",
             "超等待期", "低于赔付下限", "除外异常多"]
    ws2.append(head2)
    put_head(ws2, 1, head2, st)
    r = 2
    for t in TYPES:
        allrows = res["by_type"].get(t, [])
        if not allrows:
            continue
        rows = [x for x in allrows if "✘" not in x["status"]]
        if not rows:
            rows = allrows
        def avg(key):
            xs = [D(x[key]) for x in rows if x[key] is not None]
            return (sum(xs) / D(len(xs))) if xs else None
        waits = [D(x["wait"]) for x in rows if x["wait"] is not None and x["wait"] >= 0]
        deds = [D(x["ded"]) for x in rows if x["ded"] is not None]
        pays = [D(x["pay"]) for x in rows if x["pay"] is not None]
        excls = [D(x["excl"]) for x in rows if x["excl"] is not None]
        scores = [D(x["score"]) for x in rows if x["score"] is not None]
        def mean(xs):
            return (sum(xs) / D(len(xs))) if xs else None
        vals = [t, len(allrows), len(allrows) - len(rows), fnum(mean(waits)), WAIT_LIMIT.get(t),
                fnum(mean(deds), 2), fnum(res["med_ded"].get(t), 2), fnum(mean(pays), 1),
                fnum(mean(excls), 1), fnum(res["med_ex"].get(t), 1), fnum(mean(scores)),
                fnum(max(scores)) if scores else None, fnum(min(scores)) if scores else None,
                sum(1 for x in rows if x["over_wait"]), sum(1 for x in rows if x["under_pay"]),
                sum(1 for x in rows if x["ex_abnormal"])]
        put_row(ws2, r, vals, st, numfmt={4: "0.0", 6: "#,##0.00", 7: "#,##0.00", 8: "0.0",
                                          9: "0.0", 10: "0.0", 11: "0.0"})
        r += 1
    for j, w in enumerate([8, 8, 9, 13, 12, 13, 13, 13, 13, 11, 13, 9, 9, 10, 13, 12], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    # 口径说明
    ws3 = wb.create_sheet("口径说明")
    ws3["A1"] = "这份对比怎么算的"
    ws3["A1"].font = Font(bold=True, size=12)
    notes = [
        ("等待期上限", "医疗 30 天、重疾 90 天、意外 0 天；寿险没有统一上限，只按数值算分"),
        ("免赔额档", "0 档（0）、100 档（≤100）、500 档（≤500）、1 万 档（≤10000）、超 1 万"),
        ("赔付比例下限", "医疗 80%、重疾 100%；意外、寿险没有统一下限"),
        ("除外异常", "除外责任条数超过同险种中位数的 1.5 倍；中位数为 0 时不判异常"),
        ("医院范围", "不限 / 二级及以上 / 三甲 / 其他；三甲限制最紧"),
        ("宽松度分", "等待期 30 分（0 天满分、180 天 0 分）+ 免赔额 25 分（0 元满分、1 万 0 分）"
                 + " + 赔付比例 25 分（100% 满分）+ 除外责任 20 分（0 条满分、20 条 0 分）"),
        ("分组排名", "同险种内按宽松度分从高到低；同分并列，下一名跳号"),
        ("✘ 行怎么办", "✘ 的行按修正后的合法值算分（负数按 0、比例超 100 按 100），"
                    "修好源表再重跑，排名才作数"),
        ("口径", "只比表里填的指标，不比品牌、理赔口碑、条款细节；以合同条款为准"),
    ]
    for i, (k, v) in enumerate(notes, 3):
        ws3.cell(i, 1, k).font = Font(bold=True)
        ws3.cell(i, 2, v)
        ws3.cell(i, 1).border = st["box"]
        ws3.cell(i, 2).border = st["box"]
        ws3.cell(i, 2).alignment = st["wrap"]
    ws3.column_dimensions["A"].width = 16
    ws3.column_dimensions["B"].width = 86

    wb.save(str(out))
    return len(res["rows"])


# ---------- 输出：风险清单 ----------

def build_risks(out, res, meta, title="风险清单"):
    from openpyxl import Workbook
    from openpyxl.styles import Font
    from openpyxl.utils import get_column_letter

    st = styles()
    wb = Workbook()
    ws = wb.active
    ws.title = title
    head = ["级别", "行号", "产品", "险种", "问题", "怎么改"]
    ws.append(head)
    put_head(ws, 1, head, st)
    for i, p in enumerate(res["problems"], 2):
        put_row(ws, i, [p["lv"], p["row"] or "", p["product"], p["type"], p["what"], p["fix"]],
                st, fill=None, wrap_cols=(5, 6))
        fill = st["red"] if p["lv"] == "✘" else (st["yellow"] if p["lv"] == "⚠" else None)
        if fill:
            for j in range(1, len(head) + 1):
                ws.cell(i, j).fill = fill
    for j, w in enumerate([6, 7, 20, 8, 48, 60], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A2"

    ws2 = wb.create_sheet("统计")
    head2 = ["级别", "条数", "说明"]
    ws2.append(head2)
    put_head(ws2, 1, head2, st)
    lv_desc = {"✘": "必须改：算不出分或者数据是错的", "⚠": "留意：条款偏严或信息缺",
               "·": "看一眼：不影响合计"}
    for i, lv in enumerate(("✘", "⚠", "·"), 2):
        n = sum(1 for p in res["problems"] if p["lv"] == lv)
        put_row(ws2, i, [lv, n, lv_desc[lv]], st)
    put_row(ws2, 5, ["合计", len(res["problems"]), "行号是原表里的行号，从 1 数"], st)
    for j in range(1, 4):
        ws2.cell(5, j).font = Font(bold=True)
        ws2.cell(5, j).fill = st["green"]
    for j, w in enumerate([8, 8, 48], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))
    return len(res["problems"])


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
    best = max(scored, key=lambda e: e["score"]) if scored else None
    worst = min(scored, key=lambda e: e["score"]) if scored else None
    avg_score = (sum(D(e["score"]) for e in scored) / D(len(scored))) if scored else None
    overview = [
        ("产品数", len(res["rows"]), "表里的产品行数"),
        ("险种数", len(res["by_type"]), "医疗 / 重疾 / 意外 / 寿险"),
        ("算出宽松度分的", len(scored), "数据正常、数值齐全的行；✘ 行不计入"),
        ("平均宽松度分", fnum(avg_score), "只算数据正常且有分的行"),
        ("最宽松", best["product"] if best else "—",
         f"{fnum(best['score'])} 分" if best else "没有可比的"),
        ("最严格", worst["product"] if worst else "—",
         f"{fnum(worst['score'])} 分" if worst else "没有可比的"),
        ("超等待期上限", sum(1 for e in res["rows"] if e["over_wait"]), "按险种上限判"),
        ("低于赔付比例下限", sum(1 for e in res["rows"] if e["under_pay"]), "医疗 80%、重疾 100%"),
        ("除外责任异常多", sum(1 for e in res["rows"] if e["ex_abnormal"]), "超过同险种中位数 1.5 倍"),
        ("医院范围限三甲", sum(1 for e in res["rows"] if e["hosp"] == "三甲"), "三甲之外不报"),
        ("医疗险续保缺失", sum(1 for e in res["rows"] if e["type"] == "医疗" and not e["renew"]),
         "续保条款没填"),
        ("✘ 必须改", sum(1 for p in res["problems"] if p["lv"] == "✘"), "数据错或缺值"),
        ("⚠ 留意", sum(1 for p in res["problems"] if p["lv"] == "⚠"), "条款偏严"),
        ("· 看一眼", sum(1 for p in res["problems"] if p["lv"] == "·"), "提示"),
    ]
    for i, (k, v, note) in enumerate(overview, 2):
        put_row(ws, i, [k, v, note], st)
        ws.cell(i, 1).font = Font(bold=(k in ("产品数", "平均宽松度分")))
        if k == "平均宽松度分" and v is not None:
            ws.cell(i, 2).number_format = "0.0"
    for j, w in enumerate([20, 12, 52], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    # 按险种
    ws2 = wb.create_sheet("按险种")
    head2 = ["险种", "产品数", "✘ 不计入", "平均宽松度分", "最宽松产品", "最宽松分",
             "最严格产品", "最严格分", "超等待期", "低于赔付下限", "除外异常多"]
    ws2.append(head2)
    put_head(ws2, 1, head2, st)
    r = 2
    for t in TYPES:
        allrows = res["by_type"].get(t, [])
        if not allrows:
            continue
        rows = [x for x in allrows if "✘" not in x["status"]] or allrows
        sc = [x for x in rows if x["score"] is not None]
        b = max(sc, key=lambda x: x["score"]) if sc else None
        w2 = min(sc, key=lambda x: x["score"]) if sc else None
        avg = (sum(D(x["score"]) for x in sc) / D(len(sc))) if sc else None
        put_row(ws2, r, [t, len(allrows), len(allrows) - len(rows), fnum(avg),
                         b["product"] if b else "—",
                         fnum(b["score"]) if b else None, w2["product"] if w2 else "—",
                         fnum(w2["score"]) if w2 else None,
                         sum(1 for x in rows if x["over_wait"]),
                         sum(1 for x in rows if x["under_pay"]),
                         sum(1 for x in rows if x["ex_abnormal"])], st,
                numfmt={4: "0.0", 6: "0.0", 8: "0.0"})
        r += 1
    for j, w in enumerate([8, 8, 9, 13, 22, 9, 22, 9, 10, 13, 12], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    # 分档统计
    ws3 = wb.create_sheet("分档统计")
    ws3.append(["档位", "口径", "产品数", "平均宽松度分", "产品"])
    put_head(ws3, 1, ["档位", "口径", "产品数", "平均宽松度分", "产品"], st)
    r = 2
    for name in ("0 档", "100 档", "500 档", "1 万 档", "超 1 万"):
        rows = [e for e in scored if e["tier"] == name]
        sc = [D(e["score"]) for e in rows if e["score"] is not None]
        avg = (sum(sc) / D(len(sc))) if sc else None
        put_row(ws3, r, [f"免赔额 {name}", "按免赔额归的档（✘ 行不计）", len(rows), fnum(avg),
                         "、".join(e["product"] for e in rows[:8]) or "—"], st,
                numfmt={4: "0.0"})
        r += 1
    r += 1
    ws3.cell(r, 1, "宽松度分档").font = Font(bold=True)
    r += 1
    put_head(ws3, r, ["档位", "口径", "产品数", "占比", "产品"], st)
    r += 1
    total = len(scored)
    for name, lo, hi in (("宽松", 85, None), ("适中", 70, 85), ("严格", None, 70)):
        if lo is None:
            rows = [e for e in scored if float(e["score"]) < hi]
            how = f"< {hi} 分"
        elif hi is None:
            rows = [e for e in scored if float(e["score"]) >= lo]
            how = f"≥ {lo} 分"
        else:
            rows = [e for e in scored if lo <= float(e["score"]) < hi]
            how = f"{lo}–{hi} 分"
        share = (len(rows) / total) if total else 0
        put_row(ws3, r, [name, how, len(rows), share,
                         "、".join(e["product"] for e in rows[:8]) or "—"], st,
                numfmt={4: "0.0%"})
        r += 1
    for j, w in enumerate([18, 18, 9, 14, 52], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))
    return len(res["rows"])


# ---------- 控制台小结 ----------

def print_summary(res, meta):
    scored = res["scored"]
    print(f"读表：{meta['file']}（工作表「{meta['sheet']}」），{len(res['rows'])} 个产品")
    print("认出列：" + "、".join(CN[r] for r in ORDER if r in meta["cols"]))
    if scored:
        avg = sum(D(e["score"]) for e in scored) / D(len(scored))
        print(f"宽松度分：平均 {avg:.1f}，最高 {max(e['score'] for e in scored):.1f}，"
              f"最低 {min(e['score'] for e in scored):.1f}")

    print("\n一、条款最宽松的 5 个")
    rows = []
    for e in sorted(scored, key=lambda x: (-float(x["score"]), x["product"]))[:5]:
        rows.append([e["product"], e["type"], e["wait"], fnum(e["ded"], 0), fnum(e["pay"], 0),
                     e["excl"], fnum(e["score"]), e["rank"]])
    if rows:
        print_table(["产品", "险种", "等待期", "免赔额", "赔付%", "除外", "宽松度分", "组内排名"], rows)

    print("\n二、按险种")
    rows = []
    for t in TYPES:
        rs = [x for x in res["by_type"].get(t, []) if "✘" not in x["status"]]
        if not rs:
            continue
        sc = [D(x["score"]) for x in rs if x["score"] is not None]
        rows.append([t, len(rs), fnum(sum(sc) / D(len(sc))) if sc else "—",
                     WAIT_LIMIT.get(t, "—"),
                     sum(1 for x in rs if x["over_wait"]),
                     sum(1 for x in rs if x["under_pay"]),
                     sum(1 for x in rs if x["ex_abnormal"])])
    if rows:
        print_table(["险种", "数量", "平均分", "等待期上限", "超等待期", "低赔付", "除外异常"], rows)

    bad = sum(1 for p in res["problems"] if p["lv"] == "✘")
    warn = sum(1 for p in res["problems"] if p["lv"] == "⚠")
    info = sum(1 for p in res["problems"] if p["lv"] == "·")
    print(f"\n三、问题：✘ {bad} 条，⚠ {warn} 条，· {info} 条")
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
    x1 = hk.new_path(out_dir / "条款对比表.xlsx")
    x2 = hk.new_path(out_dir / "风险清单.xlsx")
    x3 = hk.new_path(out_dir / "汇总.xlsx")
    meta = {"file": f.name, "sheet": sheet, "cols": cols}
    build_compare(x1, res, meta)
    build_risks(x2, res, meta)
    build_summary_book(x3, res, meta)

    print_summary(res, meta)
    print("\n已生成：")
    print(f"  {x1}")
    print("    条款对比（逐产品指标 + 宽松度分 + 分组排名）+ 按险种 + 口径说明")
    print(f"  {x2}")
    print("    风险清单（✘ 必须改、⚠ 留意、· 看一眼）+ 统计")
    print(f"  {x3}")
    print("    总览 + 按险种 + 分档统计（免赔额档、宽松度分档）")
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
    x = hk.new_path(out_dir / "条款体检.xlsx")
    meta = {"file": f.name, "sheet": sheet, "cols": cols}
    build_risks(x, res, meta, title="体检问题")

    print(f"体检：{f.name}（工作表「{sheet}」），{len(res['rows'])} 个产品")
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
    print("  体检问题 + 统计；这份只查数据，不出宽松度对比。")
    return 0


# ---------- 内置例子自检 ----------

def _mk(row, product, typ, wait, ded, pay, excl, renew="1 年", hosp="二级及以上",
        obs=0, prem=100):
    return {"row": row, "product": product, "type_raw": typ, "wait_raw": wait,
            "ded_raw": ded, "pay_raw": pay, "excl_raw": excl, "renew": renew,
            "hosp_raw": hosp, "obs_raw": obs, "prem_raw": prem}


def cmd_selftest():
    print("内置例子自检（保险条款比对）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    print("\n例子 1：医疗险两条，按险种上限 30 天判等待期")
    res = analyze([
        _mk(2, "医疗A", "医疗", 30, 500, 80, 6, renew="6 年保证续保"),
        _mk(3, "医疗B", "医疗", 45, "1 万", 100, 12, renew="不保证续保"),
    ])
    a, b = res["rows"]
    ok(a["score"] == D("82.8"),
       f"医疗A 宽松度 = 30×(1−30/180)=25.0 + 25×(1−500/10000)=23.8 + 25×0.8=20.0 "
       f"+ 20×(1−6/20)=14.0 = {a['score']}（应 82.8）")
    ok(b["score"] == D("55.5"),
       f"医疗B 宽松度 = 22.5 + 0 + 25 + 8 = {b['score']}（应 55.5）")
    ok(a["rank"] == 1 and b["rank"] == 2,
       f"医疗组排名 A={a['rank']}、B={b['rank']}（应 1、2）")
    ok(any(p["lv"] == "⚠" and "超过医疗险常见的 30 天" in p["what"] for p in res["problems"]),
       "等待期 45 天 > 30 天 → 报 ⚠ 超上限")
    ok(not any("超上限" in p["what"] for p in res["problems"] if p["product"] == "医疗A"),
       "等待期正好 30 天 → 不算超")
    ok(b["tier"] == "1 万 档" and a["tier"] == "500 档",
       f"「1 万」认成 10000 → {b['tier']}；500 → {a['tier']}")

    print("\n例子 2：赔付比例下限（医疗 80%、重疾 100%）")
    res = analyze([
        _mk(2, "医疗C", "医疗", 30, 0, 79, 4),
        _mk(3, "重疾A", "重疾", 90, 0, 99, 8),
        _mk(4, "重疾B", "重疾", 90, 0, 100, 8),
    ])
    c, d1, d2 = res["rows"]
    ok(c["under_pay"] is True, "医疗 79% < 80% → 低于下限")
    ok(d1["under_pay"] is True, "重疾 99% < 100% → 低于下限")
    ok(d2["under_pay"] is False, "重疾 100% → 达标")

    print("\n例子 3：免赔额档")
    tiers = [ded_tier(parse_money(x)) for x in (0, 100, 500, 10000, 20000, "1万", "0.05万")]
    ok(tiers == ["0 档", "100 档", "500 档", "1 万 档", "超 1 万", "1 万 档", "500 档"],
       f"0/100/500/10000/20000/1万/0.05万 → {'、'.join(tiers)}")

    print("\n例子 4：除外责任超过同险种中位数 1.5 倍")
    res = analyze([
        _mk(2, "医疗D", "医疗", 30, 0, 100, 4),
        _mk(3, "医疗E", "医疗", 30, 0, 100, 4),
        _mk(4, "医疗F", "医疗", 30, 0, 100, 20),
    ])
    f = res["rows"][2]
    ok(f["ex_abnormal"] is True, "中位数 4 条，1.5 倍 = 6，20 条 → 异常")
    ok(res["rows"][0]["ex_abnormal"] is False, "4 条不异常")
    ok(res["med_ex"]["医疗"] == D(4), f"中位数 = {res['med_ex']['医疗']}（应 4）")

    print("\n例子 5：数据错的行照样报出来")
    res = analyze([
        _mk(2, "Odd", "年金险", 30, 0, 100, 4),
        _mk(3, "Neg", "意外", -5, 0, 100, 4),
        _mk(4, "Pay", "寿险", 90, 0, 120, 4),
        _mk(5, "Miss", "医疗", "", None, None, 4),
        _mk(6, "Dup", "医疗", 30, 0, 100, 4),
        _mk(7, "Dup", "医疗", 30, 0, 100, 4),
    ])
    ws_ = [p["what"] for p in res["problems"]]
    ok(any("险种不认识" in w for w in ws_), "「年金险」→ ✘ 险种不认识")
    ok(any("不能为负" in w and "等待期" in w for w in ws_), "等待期 −5 → ✘")
    ok(any("超过 100%" in w for w in ws_), "赔付比例 120 → ✘")
    ok(any("等待期天缺失" in w for w in ws_), "等待期空 → ✘ 数值缺失")
    ok(any("产品重名" in w and "第 6 行" in w for w in ws_), "同产品名第二条 → ✘ 产品重名")
    ok(res["rows"][0]["rank"] is None, "险种不认识的行不进排名")

    print("\n例子 6：医院范围与居高不下的分")
    res = analyze([
        _mk(2, "意外A", "意外", 0, 0, 100, 0),
        _mk(3, "寿险A", "寿险", 180, 10000, 50, 20),
    ])
    a2, b2 = res["rows"]
    ok(a2["score"] == D("100.0"),
       f"意外 0 天 + 0 免赔 + 100% + 0 条 = {a2['score']}（应 100.0）")
    ok(a2["rank"] == 1, "意外组只有一条 → 第 1 名")
    ok(b2["score"] == D("12.5"),
       f"寿险 180 天/1 万免赔/50%/20 条 = 0+0+12.5+0 = {b2['score']}（应 12.5）")
    ok(norm_hospital("三甲医院") == "三甲" and norm_hospital("二级及以上公立") == "二级及以上"
       and norm_hospital("不限") == "不限", "医院范围三种写法都认得")
    res_t = analyze([
        _mk(2, "意外A", "意外", 0, 0, 100, 0),
        _mk(3, "意外B", "意外", 0, 0, 100, 0),
        _mk(4, "意外错", "意外", -5, 0, 100, 0),
    ])
    ok([e["rank"] for e in res_t["rows"]] == [1, 1, None],
       "同分并列第 1，下一名不跳；✘ 行不占名次（应 1、1、—）")

    print("\n例子 7：百分比写法")
    ok(parse_pct("100%") == D(100) and parse_pct(80) == D(80) and parse_pct(0.8) == D(80)
       and parse_pct("0.9") == D(90), "100% / 80 / 0.8 / 0.9 都认")
    ok(parse_money("1万") == D(10000) and parse_money("1.5 万") == D(15000),
       "「1 万」「1.5 万」认成 10000 / 15000")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：等待期上限、免赔额档、赔付比例下限、除外责任异常、宽松度分、"
          "分组排名、医院范围、负数/超 100%/重名/缺值、百分比写法都对。")
    return 0


# ---------- 示例 ----------

SAMPLE_ROWS = [
    # (产品, 险种, 等待期天, 免赔额, 赔付比例%, 除外条数, 续保条件, 医院范围, 观察期天, 年保费)
    ("安心百万医疗 2026", "医疗", 30, 10000, 100, 6, "6 年保证续保", "二级及以上", 30, 380),
    ("康健百万医疗 B", "医疗", 90, 10000, 80, 10, "不保证续保", "二级及以上", 30, 520),
    ("无忧住院保", "医疗", 0, 0, 90, 4, "1 年，可续保", "二级及以上", 0, 260),
    ("守护重疾", "重疾", 90, 0, 100, 8, "保终身", "三甲", 90, 4800),
    ("康宁重疾", "重疾", 180, 0, 100, 12, "保终身", "二级及以上", 180, 5200),
    ("少儿重疾保", "重疾", 90, 0, 100, 6, "保至 70 岁", "不限", 90, 1800),
    ("畅行全年意外", "意外", 0, 100, 100, 5, "1 年", "二级及以上", 0, 150),
    ("全年意外保", "意外", 7, 0, 100, 4, "1 年", "不限", 0, 99),
    ("出行意外卡", "意外", 0, 0, 85, 3, "1 年", "三甲", 0, 60),
    ("定期寿险 A", "寿险", 90, 0, 100, 5, "保 20 年", "不限", 90, 1200),
    ("定期寿险 B", "寿险", 180, 0, 100, 7, "保 30 年", "不限", 180, 950),
    ("终身寿险 C", "寿险", 0, 0, 120, 6, "保终身", "不限", 0, 8800),
    ("安心百万医疗 2026", "医疗", 30, 10000, 100, 6, "6 年保证续保", "二级及以上", 30, 380),
    ("尊享门诊计划", "年金险", 30, 0, 100, 3, "1 年", "二级及以上", 30, 300),
    ("安心保", "医疗", "", 100, 80, 3, "1 年", "二级及以上", 30, 300),
    ("畅行意外夜跑版", "意外", -5, 0, 100, 4, "1 年", "不限", 0, 80),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "条款要点.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "条款要点.xlsx"
    out = hk.new_path(out)

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    wb = Workbook()
    ws = wb.active
    ws.title = "条款要点"
    ws["A1"] = "条款要点表（示例，产品名和数据都是编的，不是真实产品）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["产品", "险种", "等待期天", "免赔额", "赔付比例%", "除外责任条数",
            "续保条件", "医院范围", "观察期天", "年保费"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(SAMPLE_ROWS, 4):
        for j, v in enumerate(r, 1):
            ws.cell(i, j, v)
    for j, w in enumerate([24, 8, 10, 10, 10, 13, 16, 14, 10, 10], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("说明")
    ws2["A1"] = "这份示例故意留了这些情况"
    ws2["A1"].font = Font(bold=True, size=12)
    lines = [
        "16 行，四个险种都有；最后 4 行故意写错，用来试体检。",
        "第 15 行（第 13 条数据）：安心百万医疗 2026 和第 4 行重名 → ✘ 产品重名。",
        "第 16 行：险种写「年金险」→ ✘ 险种不认识。",
        "第 17 行：等待期空着 → ✘ 数值缺失。",
        "第 18 行：等待期 −5 天 → ✘ 天数为负。",
        "第 15 条：赔付比例 120% → ✘ 超过 100%。",
        "康健百万医疗 B 等待期 90 天 > 30 天；康宁重疾 180 天 > 90 天；全年意外保 7 天 > 0 天。",
        "康健百万医疗 B 除外 10 条；康宁重疾 12 条，可能超过同险种中位数 1.5 倍。",
        "守护重疾、出行意外卡医院范围只限三甲；安心百万医疗 2026 免赔额 1 万。",
        "跑 compare 条款要点.xlsx 看三份表；先跑 check 条款要点.xlsx 只查数据。",
    ]
    for i, t in enumerate(lines, 3):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 86

    wb.save(str(out))
    print(f"已存：{out}（条款要点 16 行 + 说明）")
    print("故意留的：产品重名 1、险种不认识 1、等待期缺失 1、天数为负 1、赔付比例超 100% 1，"
          "另有超等待期、除外偏多、限三甲、免赔 1 万等样本。")
    print("\n接着跑：compare 条款要点.xlsx　（出条款对比表、风险清单、汇总）")
    print("　　　　check 条款要点.xlsx　　（只体检，出一份体检表）")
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
    p = argparse.ArgumentParser(prog="tk.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("compare", help="出条款对比表、风险清单、汇总三份 Excel")
    c.add_argument("file", help="条款要点表（xlsx/csv）")
    c.add_argument("--sheet", help="条款表在 Excel 的第几张表")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="带文件=体检并出表；不带=内置例子自检")
    c.add_argument("file", nargs="?", help="条款要点表；不给就跑内置例子")
    c.add_argument("--sheet", help="条款表在 Excel 的第几张表")
    c.add_argument("--out-dir", help="体检表输出到哪个目录（默认当前目录）")

    c = s.add_parser("sample", help="造示例：16 行条款要点，含故意写错的行")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    return hk.run(p, {"compare": cmd_compare, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
