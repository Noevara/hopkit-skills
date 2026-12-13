"""交通事故赔偿测算：读事故要素和费用明细（伤者、年龄、户籍/常住地、责任比例、医疗费、住院天数、
误工天数、护理天数、伤残等级、被扶养人、车辆保险情况），按常用口径算医疗费、住院伙食补助、营养费、
误工费、护理费、交通费、残疾赔偿金、精神损害抚慰金、被扶养人生活费，再按交强险分项限额先赔、
超出部分按责任比例走商业三者险，算对方应赔和我方自担，出《赔偿测算.xlsx》《分项说明.md》《协商要点.md》。
全部在本机算，不联网、不调模型，也不上传任何数据。"""
from __future__ import annotations

import argparse
import re
import sys
from datetime import date, datetime
from pathlib import Path

import hk_route as hk

DISCLAIM = ("测算只按你填的事故要素和费用明细，套常用口径估算，不是法律意见，也不是保险公司的理赔结论；"
            "最终以交警的责任认定、鉴定机构的伤残结论和法院判决（或理赔协议）为准。")

HEAD_FILL = "DCE6F1"
SUM_FILL = "F2F2F2"
WARN_FILL = "FFF2CC"

# 参数表：(名称, 默认值, 单位, 说明)
PARAM_ROWS = [
    ("口径年份", 2025, "年", "参数按这一年的公开统计口径填；各省市统计公报次年公布上一年数据，换成本地的更准"),
    ("城镇居民人均可支配收入", 54000, "元/年", "残疾赔偿金的基数（城镇标准）"),
    ("农村居民人均可支配收入", 23000, "元/年", "还没统一城乡标准的地方，农村户籍按它算"),
    ("城镇居民人均消费支出", 34000, "元/年", "被扶养人生活费的基数（城镇标准）"),
    ("农村居民人均消费支出", 17000, "元/年", "还没统一城乡标准的地方用"),
    ("住院伙食补助标准", 100, "元/天", "参照当地国家机关一般工作人员出差伙食补助标准"),
    ("营养费标准", 50, "元/天", "按医嘱或鉴定确定的营养期算"),
    ("护理日工资", 200, "元/天", "当地护工同等级别护理的劳务报酬"),
    ("误工日工资", 200, "元/天", "伤者没填月收入时用它；填了按月收入 ÷ 折算天数"),
    ("月收入折算天数", 30, "天/月", "误工费按 30 天折日工资；有工资流水按实发日工资更准"),
    ("交强险医疗费用限额", 18000, "元", "2020-09-19 后新规；对方无责时限额 1800"),
    ("交强险死亡伤残限额", 180000, "元", "2020-09-19 后新规；对方无责时限额 18000"),
    ("交强险财产损失限额", 2000, "元", "只伤人不涉及车损时用不上"),
    ("城乡统一赔偿标准", "是", "", "多数省份已统一按城镇标准；还没统一的填「否」，按户籍/常住地分档"),
]

# 事故信息表的字段别名（表头或左侧项目名写哪个都认）
FIELDS = {
    "name": ("伤者姓名", "姓名", "伤者", "受害人", "伤员", "当事人"),
    "age": ("年龄", "伤者年龄", "周岁", "事故时年龄"),
    "hukou": ("户籍类型", "户籍", "户口性质", "户口类型", "户籍性质"),
    "live": ("常住地", "经常居住地", "居住地", "常住地类型", "现居住地"),
    "date": ("事故日期", "事故发生日期", "事故时间", "发生日期"),
    "fault": ("我方责任比例", "责任比例", "伤者责任比例", "本方责任比例", "责任比例（%）", "责任划分"),
    "hosp": ("住院天数", "住院日", "住院天", "住院"),
    "lost": ("误工天数", "误工", "误工期", "休息期", "休息天数"),
    "care": ("护理天数", "护理", "护理期", "护理天"),
    "care_n": ("护理人数", "护理人员", "护理人数（人）"),
    "nutr": ("营养天数", "营养期", "营养天"),
    "dis": ("伤残等级", "伤残", "伤残级别", "伤残等级（级）"),
    "ratio": ("伤残系数", "伤残赔偿系数", "伤残系数（%）"),
    "income": ("月收入", "本人月收入", "月工资", "工资", "月均收入"),
    "spirit": ("精神损害抚慰金", "精神损害", "精神抚慰金", "精神损害赔偿"),
    "jqx": ("交强险", "有无交强险", "交强险情况", "对方交强险"),
    "com": ("商业三者险保额", "商业三者险", "三者险保额", "商业险保额", "商业三者险（元）"),
    "ded": ("绝对免赔率", "商业险免赔率", "免赔率", "免赔率（%）"),
    "med": ("医疗费", "医疗费合计", "医药费", "医疗费用"),
    "traffic": ("交通费", "交通费合计", "交通费用"),
}

FIELD_CN = {
    "name": "伤者姓名", "age": "年龄", "hukou": "户籍类型", "live": "常住地", "date": "事故日期",
    "fault": "我方责任比例", "hosp": "住院天数", "lost": "误工天数", "care": "护理天数",
    "care_n": "护理人数", "nutr": "营养天数", "dis": "伤残等级", "ratio": "伤残系数",
    "income": "月收入", "spirit": "精神损害抚慰金", "jqx": "交强险", "com": "商业三者险保额",
    "ded": "绝对免赔率", "med": "医疗费", "traffic": "交通费",
}

COST_ALIAS = {
    "医疗费": ("医疗", "医药", "住院费", "手术", "检查", "门诊", "药", "康复"),
    "交通费": ("交通", "打车", "车费", "救护车", "路费"),
}

# 精神损害抚慰金参考区间（元）：按伤残等级，取中值作建议值
SPIRIT = {1: (40000, 50000), 2: (30000, 40000), 3: (24000, 30000), 4: (20000, 24000),
          5: (15000, 20000), 6: (12000, 15000), 7: (10000, 12000), 8: (8000, 10000),
          9: (5000, 8000), 10: (2000, 5000), 0: (0, 0)}

CN_NUM = {"一": 1, "二": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9, "十": 10}

EXCEL_EPOCH = datetime(1899, 12, 30)
FW = str.maketrans("０１２３４５６７８９．％：　", "0123456789.%: ")


# ---------- 小工具 ----------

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
    t = str(s or "").replace("\n", "").replace("\r", "").translate(FW)
    t = re.sub(r"[（(][^）)]*[）)]", "", t)
    return re.sub(r"[\s　]", "", t).lower().replace("*", "")


def dw(s):
    import unicodedata
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n, right=False):
    s = str(s)
    k = max(0, n - dw(s))
    return (" " * k + s) if right else (s + " " * k)


def print_table(head, rows):
    widths = [max([dw(h)] + [dw(r[i]) if i < len(r) else 0 for r in rows]) for i, h in enumerate(head)]
    print("  ".join(pad(h, w) for h, w in zip(head, widths)))
    print("  ".join("-" * w for w in widths))
    for r in rows:
        print("  ".join(pad(r[i] if i < len(r) else "", w, i > 0) for i, w in enumerate(widths)))


def money(x, nd=2):
    if x is None:
        return ""
    v = round(float(x), nd)
    if v == int(v):
        return f"{int(v):,}"
    return f"{v:,.{nd}f}"


def to_num(v, pct=False):
    """把 50000、5万、50,000 元、70%、0.7、3.5万 之类转成数；认不出返回 None"""
    if v is None or v == "":
        return None
    if isinstance(v, (int, float)):
        x = float(v)
    else:
        t = str(v).translate(FW).replace(",", "").strip()
        if not t:
            return None
        m = re.search(r"-?\d+(?:\.\d+)?", t)
        if not m:
            return None
        x = float(m.group())
        if "万" in t:
            x *= 10000
        if ("千" in t) and "万" not in t:
            x *= 1000
    if pct:
        if "%" in str(v) or (0 < x <= 1 and isinstance(v, str)):
            x = x * 100 if x <= 1 else x
    return round(x, 4)


def parse_date(v):
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    t = str(v or "").strip().translate(FW)
    if not t:
        return None
    m = re.match(r"^(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})", t)
    if m:
        try:
            return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            return None
    if re.fullmatch(r"\d{4,6}(\.0+)?", t):
        n = int(float(t))
        if 20000 <= n <= 80000:
            return (EXCEL_EPOCH + __import__("datetime").timedelta(days=n)).date()
    return None


def parse_level(v):
    """伤残等级：十级 / 10 / 10级 / 无 / 0 → 整数；认不出 None"""
    t = norm(v)
    if not t or t in ("无", "不构成", "不构成伤残", "无伤残", "没有", "0", "0级", "无级别"):
        return 0
    m = re.search(r"([一二三四五六七八九十]|\d+)", t)
    if not m:
        return None
    g = m.group(1)
    if g.isdigit():
        return int(g)
    return 10 if g == "十" else CN_NUM[g]


def is_urban(v):
    t = norm(v)
    if not t:
        return None
    if any(k in t for k in ("农村", "农业", "乡村", "乡镇")):
        return False
    if any(k in t for k in ("城镇", "城市", "非农业", "居民", "市区", "城区")):
        return True
    return None


def yes(v):
    return norm(v) in ("是", "有", "1", "y", "yes", "true", "有效", "已投", "投保", "有交强险")


def no(v):
    return norm(v) in ("否", "无", "0", "n", "no", "false", "没有", "未投")


# ---------- 读表 ----------

def read_book(f, params=None):
    from openpyxl import load_workbook
    wb = load_workbook(str(f), data_only=True)

    def pick(*keys):
        for ws in wb.worksheets:
            if any(k in ws.title for k in keys):
                return ws
        return None

    info = pick("事故", "信息", "要素", "赔偿", "基本")
    cost = pick("费用", "明细", "票据")
    dep = pick("扶养")
    if info is None:
        info = wb.worksheets[0]
    if cost is info:
        cost = None
    if dep is info:
        dep = None
    rest = [w for w in wb.worksheets if w is not info and w is not cost and w is not dep]
    if cost is None and rest:
        cost = rest.pop(0)
    if dep is None and rest:
        dep = rest.pop(0)

    d = {"src": f, "sheets": [ws.title for ws in wb.worksheets], "info_sheet": info.title,
         "cost_sheet": cost.title if cost else "", "dep_sheet": dep.title if dep else ""}
    d.update(read_info(info))
    d["costs"] = read_costs(cost) if cost else []
    d["deps"] = read_deps(dep) if dep else []
    d["params"] = dict(default_params())
    d["param_src"] = "内置默认值"
    if params:
        over = read_params(params)
        if over:
            d["params"].update(over)
            d["param_src"] = f"{Path(params).name}（{len(over)} 项覆盖）"
    return d


def read_info(ws):
    got = {}
    rev = {norm(a): k for k, al in FIELDS.items() for a in al}
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=4, values_only=True):
        cells = list(row)
        for i, c in enumerate(cells):
            if c is None:
                continue
            key = rev.get(norm(c))
            if key and key not in got:
                val = cells[i + 1] if i + 1 < len(cells) else None
                if val not in (None, ""):
                    got[key] = val
                break
    return got


def read_costs(ws):
    rows = []
    head = None
    for i, row in enumerate(ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=8, values_only=True)):
        cells = list(row)
        if head is None:
            joined = [norm(c) for c in cells]
            if any(("金额" in j) or ("费用" in j) or ("项目" in j) or ("类别" in j) for j in joined):
                head = {"kind": next((j for j, c in enumerate(joined) if "类别" in c or "类型" in c), None),
                        "item": next((j for j, c in enumerate(joined) if "项目" in c or "名称" in c), None),
                        "amt": next((j for j, c in enumerate(joined) if "金额" in c), None),
                        "note": next((j for j, c in enumerate(joined) if "凭证" in c or "备注" in c or "说明" in c), None)}
                continue
            head = {"kind": None, "item": 0, "amt": 1, "note": 2}
        if not any(c not in (None, "") for c in cells):
            continue

        def g(key):
            j = head.get(key)
            return cells[j] if (j is not None and j < len(cells)) else None

        kind, item, amt = g("kind"), g("item"), g("amt")
        if amt is None:
            continue
        a = to_num(amt)
        if a is None:
            continue
        label = sval(kind) or sval(item)
        cat = "其他"
        for k, words in COST_ALIAS.items():
            if any(w in label for w in words):
                cat = k
                break
        rows.append({"cat": cat, "item": sval(item) or label, "amt": a, "note": sval(g("note"))})
    return rows


def read_deps(ws):
    out = []
    head = None
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=8, values_only=True):
        cells = list(row)
        if head is None:
            joined = [norm(c) for c in cells]
            if any("姓名" in j or "关系" in j or "年龄" in j for j in joined):
                head = {"name": next((j for j, c in enumerate(joined) if "姓名" in c or "名字" in c), 0),
                        "rel": next((j for j, c in enumerate(joined) if "关系" in c), 1),
                        "age": next((j for j, c in enumerate(joined) if "年龄" in c), 2),
                        "sup": next((j for j, c in enumerate(joined) if "扶养人" in c or "共同" in c), 3),
                        "note": next((j for j, c in enumerate(joined) if "备注" in c or "说明" in c or "情况" in c), 4)}
                continue
            head = {"name": 0, "rel": 1, "age": 2, "sup": 3, "note": 4}
        if not any(c not in (None, "") for c in cells):
            continue

        def g(key):
            j = head.get(key)
            return cells[j] if (j is not None and j < len(cells)) else None

        name, age = sval(g("name")), to_num(g("age"))
        if not name and age is None:
            continue
        if norm(name) in ("姓名", "被扶养人") or norm(g("rel")) in ("关系",):
            continue
        out.append({"name": name, "rel": sval(g("rel")), "age": age,
                    "sup": to_num(g("sup")), "note": sval(g("note"))})
    return out


def read_params(f):
    from openpyxl import load_workbook
    wb = load_workbook(str(f), data_only=True)
    ws = next((w for w in wb.worksheets if "参数" in w.title), wb.worksheets[0])
    rev = {norm(n): n for n, *_ in PARAM_ROWS}
    over = {}
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=4, values_only=True):
        cells = list(row)
        for i, c in enumerate(cells):
            k = rev.get(norm(c)) if c is not None else None
            if k:
                val = next((x for x in cells[i + 1:] if x not in (None, "")), None)
                if val is None:
                    continue
                if k == "城乡统一赔偿标准":
                    over[k] = "是" if not no(val) else "否"
                elif k == "口径年份":
                    v = to_num(val)
                    over[k] = int(v) if v else val
                else:
                    v = to_num(val)
                    if v is not None:
                        over[k] = v
                break
    return over


def default_params():
    return {n: v for n, v, *rest in PARAM_ROWS}


# ---------- 解析成结构化数据 ----------

def build(d):
    raw = d
    p = d["params"]
    urban = True
    if norm(p.get("城乡统一赔偿标准")) == "否":
        h = is_urban(raw.get("hukou"))
        lv = is_urban(raw.get("live"))
        urban = (lv if lv is not None else (h if h is not None else True))
    e = {
        "name": sval(raw.get("name")) or "伤者",
        "age": to_num(raw.get("age")),
        "urban": urban,
        "hukou": sval(raw.get("hukou")),
        "live": sval(raw.get("live")),
        "date": parse_date(raw.get("date")),
        "fault": None,
        "hosp": to_num(raw.get("hosp")),
        "lost": to_num(raw.get("lost")),
        "care": to_num(raw.get("care")),
        "care_n": to_num(raw.get("care_n")),
        "nutr": to_num(raw.get("nutr")),
        "level": parse_level(raw.get("dis")),
        "ratio_raw": to_num(raw.get("ratio")),
        "income": to_num(raw.get("income")),
        "spirit_raw": to_num(raw.get("spirit")),
        "jqx": True,
        "com": to_num(raw.get("com")),
        "ded": to_num(raw.get("ded")),
        "med_direct": to_num(raw.get("med")),
        "traffic_direct": to_num(raw.get("traffic")),
    }
    f = to_num(raw.get("fault"), pct=True)
    if f is not None and isinstance(raw.get("fault"), float) and 0 < f < 1:
        f = f * 100          # 0.7 这种写法当比例
    e["fault"] = f
    if raw.get("jqx") is not None:
        e["jqx"] = not no(raw.get("jqx"))
    if e["care_n"] is None:
        e["care_n"] = 1
    if e["nutr"] is None:
        e["nutr"] = e["hosp"] or 0
    if e["com"] is None:
        e["com"] = 1000000
    if e["ded"] is None:
        e["ded"] = 0
    elif 0 < e["ded"] <= 1:
        e["ded"] = e["ded"] * 100

    cats = {}
    for c in raw["costs"]:
        cats[c["cat"]] = cats.get(c["cat"], 0) + c["amt"]
    e["med"] = cats.get("医疗费", 0) or (e["med_direct"] or 0)
    e["med_src"] = "费用明细里的医疗费合计" if cats.get("医疗费") else ("事故信息里的医疗费" if e["med_direct"] else "没填")
    e["traffic"] = cats.get("交通费", 0) or (e["traffic_direct"] or 0)
    e["traffic_src"] = "费用明细里的交通费合计" if cats.get("交通费") else ("事故信息里的交通费" if e["traffic_direct"] else "没填")
    e["other"] = cats.get("其他", 0)
    e["costs"] = raw["costs"]
    e["deps"] = raw["deps"]
    e["urban_all"] = norm(p.get("城乡统一赔偿标准")) != "否"
    return e


def derive(e, p):
    """算伤残系数、赔偿年限、日工资"""
    if e["ratio_raw"] is not None and e["ratio_raw"]:
        r = e["ratio_raw"]
        coef = r / 100 if r > 1 else r
    else:
        lv = e["level"] or 0
        coef = max(0.0, (11 - lv) * 0.10) if lv else 0.0
    e["coef"] = round(coef, 4)
    age = e["age"]
    if age is None:
        e["years"] = 20
        e["years_note"] = "年龄没填，按 20 年算"
    elif age >= 75:
        e["years"] = 5
        e["years_note"] = "75 岁以上按 5 年"
    elif age > 60:
        e["years"] = 20 - int(age - 60)
        e["years_note"] = f"{int(age)} 岁，60 岁以上每增 1 岁减 1 年：20 − {int(age - 60)}"
    else:
        e["years"] = 20
        e["years_note"] = "60 岁以下按 20 年"
    days = p.get("月收入折算天数") or 30
    if e["income"] and e["income"] > 0:
        e["day_wage"] = e["income"] / days
        e["wage_note"] = f"月收入 {money(e['income'])} ÷ {int(days)} 天"
    else:
        e["day_wage"] = p.get("误工日工资") or 200
        e["wage_note"] = "没填月收入，用参数表的误工日工资"
    return e


# ---------- 计算 ----------

def compute(e, p):
    items = []

    def add(key, name, amount, formula, basis, pool):
        items.append({"key": key, "name": name, "amt": round(float(amount), 2),
                      "formula": formula, "basis": basis, "pool": pool})

    med = e["med"] or 0
    add("med", "医疗费", med, "按票据合计",
        f"挂号、检查、治疗、药费、住院费的票据总额（来源：{e['med_src']}）", "医疗")

    hosp = e["hosp"] or 0
    add("meal", "住院伙食补助费", hosp * (p.get("住院伙食补助标准") or 0),
        f"{hosp:g} 天 × {money(p.get('住院伙食补助标准'))} 元/天",
        "按住院天数 × 当地补助标准", "医疗")

    nutr = e["nutr"] or 0
    add("nutr", "营养费", nutr * (p.get("营养费标准") or 0),
        f"{nutr:g} 天 × {money(p.get('营养费标准'))} 元/天",
        "按医嘱或鉴定确定的营养期 × 当地标准", "医疗")

    lost = e["lost"] or 0
    add("lost", "误工费", lost * e["day_wage"],
        f"{lost:g} 天 × {money(e['day_wage'])} 元/天（{e['wage_note']}）",
        "按误工时间 × 本人日工资；没固定收入的按当地同行业平均工资", "伤残")

    care = e["care"] or 0
    cn = e["care_n"] or 1
    add("care", "护理费", care * cn * (p.get("护理日工资") or 0),
        f"{care:g} 天 × {cn:g} 人 × {money(p.get('护理日工资'))} 元/天",
        "按护理天数 × 护理人数 × 当地护工劳务报酬", "伤残")

    add("traffic", "交通费", e["traffic"] or 0, "按票据合计",
        f"就医、转院、处理事故实际发生的交通费（来源：{e['traffic_src']}）", "伤残")

    dis = 0.0
    base = (p.get("城镇居民人均可支配收入") if e["urban"] else p.get("农村居民人均可支配收入")) or 0
    if e["coef"]:
        dis = base * e["years"] * e["coef"]
        add("dis", "残疾赔偿金", dis,
            f"{money(base)} × {e['years']} 年 × {e['coef'] * 100:.0f}%",
            f"{'城镇' if e['urban'] else '农村'}居民人均可支配收入口径；{e['years_note']}；"
            f"伤残系数 {e['coef'] * 100:.0f}%（{e['level']} 级）", "伤残")
    else:
        add("dis", "残疾赔偿金", 0, "未构成伤残，不计", "没填伤残等级或填「无」", "伤残")

    if e["spirit_raw"] is not None:
        sp = e["spirit_raw"]
        sp_note = "按你填的金额"
    else:
        lo, hi = SPIRIT.get(e["level"] or 0, (0, 0))
        sp = (lo + hi) / 2 if hi else 0
        sp_note = f"参考区间 {money(lo)}–{money(hi)} 元，取中值"
    add("spirit", "精神损害抚慰金", sp,
        "按伤残等级参考区间取中值" if e["spirit_raw"] is None else "按填写的金额",
        f"{e['level'] or 0} 级伤残；{sp_note}；法院一般按过错程度、后果、当地生活水平酌定", "伤残")

    dep_total, dep_rows = 0.0, []
    if e["deps"] and e["coef"]:
        cons = (p.get("城镇居民人均消费支出") if e["urban"] else p.get("农村居民人均消费支出")) or 0
        annual = []
        for dp in e["deps"]:
            age = dp["age"] if dp["age"] is not None else 0
            rel = dp["rel"] or ""
            minor = (age < 18) or any(k in rel for k in ("子", "女", "未成年"))
            if minor:
                yrs = max(0, 18 - int(age))
                kind = "未成年"
            elif age >= 75:
                yrs, kind = 5, "成年无劳动能力"
            elif age > 60:
                yrs, kind = 20 - int(age - 60), "成年无劳动能力"
            else:
                yrs, kind = 20, "成年无劳动能力"
            sup = dp["sup"] if dp["sup"] and dp["sup"] > 0 else 1
            a = cons * e["coef"] / sup
            annual.append({"dp": dp, "yrs": yrs, "sup": sup, "a": a, "kind": kind})
        total_annual = sum(x["a"] for x in annual)
        scale = 1.0
        if total_annual > cons and total_annual > 0:
            scale = cons / total_annual
        for x in annual:
            amt = x["a"] * scale * x["yrs"]
            dep_total += amt
            dep_rows.append({"name": x["dp"]["name"] or "被扶养人", "rel": x["dp"]["rel"],
                             "age": x["dp"]["age"], "yrs": x["yrs"], "sup": x["sup"],
                             "kind": x["kind"], "amt": round(amt, 2)})
        dep_total = round(dep_total, 2)
        note = "、".join(f"{r['name']}（{r['yrs']} 年 ÷ {r['sup']:g} 人扶养）" for r in dep_rows)
        add("dep", "被扶养人生活费", dep_total,
            f"{money(cons)} × 伤残系数 {e['coef'] * 100:.0f}% ÷ 共同扶养人数 × 扶养年限",
            ("数百名被扶养人的年赔偿总额不超过人均消费支出，已按上限分摊；" if scale < 1 else "")
            + note, "伤残")
    else:
        add("dep", "被扶养人生活费", 0, "没有填被扶养人，不计" if not e["deps"] else "未构成伤残，不计",
            "被扶养人：未成年人算到 18 岁，成年人无劳动能力算 20 年（60 岁以上递减、75 岁以上 5 年）", "伤残")

    if e["other"]:
        add("other", "其他合理费用", e["other"], "按票据合计",
            "鉴定费、复印费、辅助器具等实际支出（费用明细里「其他」类）", "其他")

    total = round(sum(i["amt"] for i in items), 2)
    pool = {}
    for i in items:
        pool[i["pool"]] = round(pool.get(i["pool"], 0) + i["amt"], 2)
    return {"items": items, "total": total, "pool": pool, "deps": dep_rows}


def settle(e, p, calc):
    pool = calc["pool"]
    med_pool = pool.get("医疗", 0)
    dis_pool = pool.get("伤残", 0)
    other_pool = pool.get("其他", 0)

    jq_med_cap = p.get("交强险医疗费用限额") or 0
    jq_dis_cap = p.get("交强险死亡伤残限额") or 0
    if not e["jqx"]:
        jq_med_cap = jq_dis_cap = 0
    jq_med = round(min(med_pool, jq_med_cap), 2)
    jq_dis = round(min(dis_pool, jq_dis_cap), 2)
    jq_total = round(jq_med + jq_dis, 2)

    over_med = round(med_pool - jq_med, 2)
    over_dis = round(dis_pool - jq_dis, 2)
    over = round(over_med + over_dis + other_pool, 2)

    fault = (e["fault"] or 0) / 100.0
    other_share = max(0.0, 1 - fault)
    com_base = round(over * other_share, 2)
    com_cap = (e["com"] or 0) * (1 - (e["ded"] or 0) / 100.0)
    com_pay = round(min(com_base, com_cap), 2)
    other_pay = round(com_base - com_pay, 2)

    mine = round(over * fault, 2)
    theirs_total = round(jq_total + com_pay + other_pay, 2)
    return {"jq_med": jq_med, "jq_dis": jq_dis, "jq_total": jq_total,
            "med_pool": med_pool, "dis_pool": dis_pool, "other_pool": other_pool,
            "over_med": over_med, "over_dis": over_dis, "over": over,
            "fault": fault, "other_share": other_share, "com_base": com_base,
            "com_cap": round(com_cap, 2), "com_pay": com_pay, "other_pay": other_pay,
            "mine": mine, "theirs": theirs_total,
            "check": round(theirs_total + mine, 2), "total": calc["total"]}


# ---------- 数据检查 ----------

def audit(e, p, d):
    bad, warn = [], []

    def add(box, where, what, how):
        box.append({"lv": "✘" if box is bad else "⚠", "where": where, "what": what, "how": how})

    if e["fault"] is None:
        add(bad, "事故信息·责任比例", "没填我方责任比例，责任分摊算不出来", "填 0–100 的数字，比如伤者次责填 30")
    elif e["fault"] < 0 or e["fault"] > 100:
        add(bad, "事故信息·责任比例", f"责任比例是 {e['fault']:g}%，超出 0–100", "按认定书写，填 70 表示伤者负 70%")
    if e["age"] is None:
        add(bad, "事故信息·年龄", "没填年龄，残疾赔偿金年限只能按 20 年估", "填周岁，比如 30")
    elif e["age"] < 0 or e["age"] > 120:
        add(bad, "事故信息·年龄", f"年龄 {e['age']:g} 不像正常的周岁", "改成实际岁数，婴儿填 0")
    if e["hosp"] is None:
        add(bad, "事故信息·住院天数", "没填住院天数，住院伙食补助算不出来", "按出院小结填，没住院填 0")
    elif e["hosp"] < 0:
        add(bad, "事故信息·住院天数", f"住院天数是负的（{e['hosp']:g}）", "改成实际天数")
    if (e["med"] or 0) <= 0:
        add(bad, "费用明细·医疗费", "医疗费是 0 或空", "按票据合计填，或把票据逐条填进费用明细")

    hosp = e["hosp"] or 0
    for key, label, why in (("lost", "误工天数", "住院期间不可能正常上班"),
                            ("care", "护理天数", "住院期间需要护理")):
        v = e[key]
        if v is None:
            add(bad, f"事故信息·{label}", f"没填{label}", "按医嘱、鉴定或单位证明填；没有就填 0")
            continue
        if v < 0:
            add(bad, f"事故信息·{label}", f"{label}是负的（{v:g}）", "改成实际天数")
        elif hosp and v == 0:
            add(warn, f"事故信息·{label}", f"{label}填了 0，但住院了 {hosp:g} 天",
                "不主张这一项（比如已退休不主张误工）就保留 0；要主张的话至少等于住院天数")
        elif hosp and v < hosp:
            add(bad, f"事故信息·{label}", f"{label}（{v:g} 天）少于住院天数（{hosp:g} 天）",
                f"{why}，{label}至少等于住院天数 {hosp:g}；确实不用护理的，住院天数也核对一下")
        elif v > 365:
            add(warn, f"事故信息·{label}", f"{label}（{v:g} 天）超过一年", "超过一年一般要做误工期/护理期鉴定")
        elif hosp and v > hosp * 3 and v > 180:
            add(warn, f"事故信息·{label}", f"{label}（{v:g} 天）超过住院天数的 3 倍且超过半年",
                "长期休息或护理要有医院证明或误工期/护理期鉴定，没有会被砍")
    nutr = e["nutr"] or 0
    if hosp and nutr > hosp * 2:
        add(warn, "事故信息·营养天数", f"营养天数（{nutr:g}）超过住院天数的 2 倍",
            "营养期要有医嘱或鉴定意见，否则容易被砍")
    if nutr < 0:
        add(bad, "事故信息·营养天数", "营养天数是负的", "改成实际天数")

    if e["level"] is None:
        add(bad, "事故信息·伤残等级", "伤残等级认不出（既不是 1–10 级，也不是「无」）", "填 1–10 的数字或「十级」，不构成伤残填「无」")
    elif e["level"] < 0 or e["level"] > 10:
        add(bad, "事故信息·伤残等级", f"伤残等级 {e['level']} 越界（只能是 1–10 级，0 表示无伤残）", "按鉴定意见填 1–10")
    if e["ratio_raw"] is not None:
        r = e["ratio_raw"]
        if r < 0 or r > 100:
            add(bad, "事故信息·伤残系数", f"伤残系数填了 {r:g}（百分比口径应为 0–100）", "十级填 10，九级填 20；也可改成填伤残等级")
        elif e["level"] and abs(r - (11 - e["level"]) * 10) > 1:
            add(warn, "事故信息·伤残系数", f"伤残系数 {r:g}% 和 {e['level']} 级伤残（{(11 - e['level']) * 10}%）对不上",
                "多处伤残会叠加，单处伤残按等级算；两处不一致时确认以哪个为准")

    for key, label in (("med", "医疗费"), ("traffic", "交通费"), ("income", "月收入"),
                       ("com", "商业三者险保额"), ("spirit_raw", "精神损害抚慰金")):
        v = e.get(key)
        if v is not None and v < 0:
            add(bad, f"事故信息·{label}", f"{label}是负值（{v:g}）", "金额不能为负，改成实际数")
    for c in d["costs"]:
        if c["amt"] < 0:
            add(bad, f"费用明细·{c['item'] or c['cat']}", f"金额是负值（{c['amt']:g}）", "改成正数；退款单独记一笔并说明")
    if e["com"] == 0:
        add(warn, "事故信息·商业三者险保额", "商业三者险保额填了 0", "没买三者险就填 0，超出交强险的部分对方要自掏")
    if (e["ded"] or 0) > 100 or (e["ded"] or 0) < 0:
        add(bad, "事故信息·绝对免赔率", f"免赔率 {e['ded']:g}% 不在 0–100 之间", "一般 0，保单有约定的按约定填")

    for i, dp in enumerate(e["deps"], 1):
        where = f"被扶养人·第 {i} 行（{dp['name'] or '没写姓名'}）"
        if dp["age"] is None:
            add(bad, where, "没填年龄，扶养年限算不出来", "未成年填实际年龄，成年填周岁")
        elif dp["age"] < 0 or dp["age"] > 120:
            add(bad, where, f"年龄 {dp['age']:g} 不像正常周岁", "改成实际岁数")
        if not dp["sup"] or dp["sup"] <= 0:
            add(warn, where, "共同扶养人数没填或填了 0", "按 1 人算；父母健在的一般填 2")
        if not dp["rel"] and (dp["age"] or 0) >= 18:
            add(warn, where, "成年被扶养人没写关系", "写父子、母子、配偶等；成年还要证明无劳动能力又无生活来源")
    if not e["deps"] and e["coef"]:
        add(warn, "被扶养人", "构成伤残但没填被扶养人", "有未成年子女或年迈无收入的父母，可以一并主张；没有就不用管")
    if e["date"] is None:
        add(warn, "事故信息·事故日期", "事故日期认不出（不影响测算）", "写成 2026-09-12 这样；只写「9月12日」认不出")
    if not e["jqx"]:
        add(warn, "事故信息·交强险", "对方没有交强险", "按无交强险处理：全部损失直接按责任比例分，对方自掏")
    return bad + warn


def issue_counts(issues):
    return sum(1 for i in issues if i["lv"] == "✘"), sum(1 for i in issues if i["lv"] == "⚠")


# ---------- Excel ----------

def _sheet_head(ws, head, widths, row=1):
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.row_dimensions[row].height = 26


def _title(ws, text, span=5, size=13):
    from openpyxl.styles import Font
    ws["A1"] = text
    ws["A1"].font = Font(bold=True, size=size)
    if span > 1:
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=span)
    ws.row_dimensions[1].height = 24


def write_xlsx(out, e, p, calc, st, src):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    thin = Side(style="thin", color="B4B4B4")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    wrap = Alignment(vertical="top", wrap_text=True)

    wb = Workbook()
    ws = wb.active
    ws.title = "分项测算"
    _title(ws, f"交通事故赔偿测算 · {e['name']}（{src}）", 5)
    _sheet_head(ws, ["序号", "赔偿项目", "金额（元）", "计算式", "口径说明"], [6, 18, 14, 34, 52], row=2)
    r = 3
    for i, it in enumerate(calc["items"], 1):
        ws.cell(r, 1, i)
        ws.cell(r, 2, it["name"])
        c = ws.cell(r, 3, it["amt"])
        c.number_format = "#,##0.00"
        ws.cell(r, 4, it["formula"])
        ws.cell(r, 5, it["basis"])
        for j in range(1, 6):
            ws.cell(r, j).border = box
            ws.cell(r, j).alignment = wrap
        r += 1
    ws.cell(r, 2, "合计").font = Font(bold=True)
    c = ws.cell(r, 3, calc["total"])
    c.number_format = "#,##0.00"
    c.font = Font(bold=True)
    for j in range(1, 6):
        ws.cell(r, j).border = box
        ws.cell(r, j).fill = PatternFill("solid", fgColor=SUM_FILL)
    r += 2
    ws.cell(r, 2, f"口径年份 {p.get('口径年份')}；参数表见「参数表」页，可改了用 --params 传回来重算").font = Font(italic=True, size=9)

    # 保险赔付
    ws = wb.create_sheet("保险赔付")
    _title(ws, "保险赔付：先交强险分项限额，超出部分按责任比例走商业三者险", 5)
    _sheet_head(ws, ["分项", "限额（元）", "分项损失（元）", "交强险赔付（元）", "超出限额（元）"],
                [30, 14, 14, 15, 14], row=2)
    rows = [
        ("医疗费用赔偿（医疗费 + 住院伙食补助 + 营养费）", p.get("交强险医疗费用限额") if e["jqx"] else 0,
         st["med_pool"], st["jq_med"], st["over_med"]),
        ("死亡伤残赔偿（误工、护理、交通、残疾、精神、被扶养人）", p.get("交强险死亡伤残限额") if e["jqx"] else 0,
         st["dis_pool"], st["jq_dis"], st["over_dis"]),
        ("财产损失（本表未填车辆损失）", p.get("交强险财产损失限额") if e["jqx"] else 0, 0, 0, 0),
    ]
    r = 3
    for row in rows:
        for j, v in enumerate(row, 1):
            c = ws.cell(r, j, v)
            if j > 1:
                c.number_format = "#,##0.00"
            c.border = box
            c.alignment = wrap
        r += 1
    for j, v in enumerate(["交强险合计", "", "", st["jq_total"], ""], 1):
        c = ws.cell(r, j, v)
        if j == 4:
            c.number_format = "#,##0.00"
        c.font = Font(bold=True)
        c.border = box
        c.fill = PatternFill("solid", fgColor=SUM_FILL)
    r += 2

    ws.cell(r, 1, "商业三者险").font = Font(bold=True)
    r += 1
    biz = [
        ("商业三者险保额（元）", e["com"]),
        ("绝对免赔率（%）", e["ded"]),
        ("可赔额度（元，保额 ×（1−免赔率））", st["com_cap"]),
        ("超出交强险的损失（元）", st["over"]),
        (f"对方责任比例（{st['other_share'] * 100:.0f}%）应承担（元）", st["com_base"]),
        ("商业三者险实际赔付（元）", st["com_pay"]),
        ("对方车主自付（元，超过保额的部分）", st["other_pay"]),
    ]
    for name, v in biz:
        ws.cell(r, 1, name)
        c = ws.cell(r, 2, v)
        c.number_format = "#,##0.00" if "率" not in name else "0.00"
        ws.cell(r, 1).border = box
        c.border = box
        r += 1
    r += 1
    ws.cell(r, 1, "赔付顺序").font = Font(bold=True, size=10)
    r += 1
    for line in [
        "1. 对方交强险在分项限额内先赔，有责时不按责任比例打折（医疗 18000、死亡伤残 180000）；",
        "2. 超出限额的部分，按对方责任比例由对方商业三者险赔，保额不够的由对方车主自付；",
        "3. 剩下的按我方责任比例由我方自行承担（我方车上人员险或自己的意外险另算）。",
    ]:
        ws.cell(r, 1, line)
        r += 1

    # 责任分摊
    ws = wb.create_sheet("责任分摊")
    _title(ws, "责任分摊：谁出多少", 4)
    _sheet_head(ws, ["项目", "比例", "金额（元）", "说明"], [34, 12, 16, 46], row=2)
    rows = [
        ("损失总额", "", st["total"], "分项测算的合计"),
        ("交强险赔付（不分责任）", "", st["jq_total"], "对方交强险在分项限额内先赔"),
        ("超出交强险的部分", "", st["over"], "总额 − 交强险赔付"),
        (f"我方自担（我方责任 {st['fault'] * 100:.0f}%）", f"{st['fault'] * 100:.0f}%", st["mine"],
         "超出交强险部分 × 我方责任比例；交强险赔的部分不按比例分摊"),
        (f"对方承担（对方责任 {st['other_share'] * 100:.0f}%）", f"{st['other_share'] * 100:.0f}%", st["com_base"],
         "超出交强险部分 × 对方责任比例"),
        ("　其中：商业三者险", "", st["com_pay"], "对方保险公司赔"),
        ("　其中：对方自付", "", st["other_pay"], "超过保额部分由车主自己掏"),
        ("对方已通过交强险赔的", "", st["jq_total"], "不占责任比例"),
        ("对方合计应赔", "", st["theirs"], "交强险 + 商业三者险 + 对方自付"),
        ("校验：对方应赔 + 我方自担", "", st["check"], f"应等于损失总额 {money(st['total'])}"),
    ]
    r = 3
    for row in rows:
        for j, v in enumerate(row, 1):
            c = ws.cell(r, j, v)
            if j == 3:
                c.number_format = "#,##0.00"
            c.border = box
            c.alignment = wrap
        r += 1

    # 参数表
    ws = wb.create_sheet("参数表")
    _title(ws, f"参数表（口径年份 {p.get('口径年份')}）—— 改成自己省市的数，用 --params 传回来重算", 4)
    _sheet_head(ws, ["参数", "值", "单位", "说明"], [30, 14, 10, 62], row=2)
    r = 3
    for name, val, unit, note in PARAM_ROWS:
        ws.cell(r, 1, name)
        c = ws.cell(r, 2, p.get(name, val))
        if isinstance(p.get(name, val), (int, float)):
            c.number_format = "#,##0.##"
        ws.cell(r, 3, unit)
        ws.cell(r, 4, note)
        for j in range(1, 5):
            ws.cell(r, j).border = box
            ws.cell(r, j).alignment = wrap
        r += 1
    r += 1
    ws.cell(r, 1, "提示：这张表可以直接改（值写在 B 列），另存后用 --params 参数表.xlsx 传回去，"
                  "所有分项会按新参数重算；把「口径年份」改成本地统计公报的年份，别混用不同年份的数。")
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
    ws.cell(r, 1).alignment = wrap

    wb.save(str(out))


# ---------- Markdown ----------

def detail_md(e, p, calc, st, src):
    L = []
    L.append(f"# 赔偿分项说明 · {e['name']}")
    L.append("")
    L.append(f"来源：{src}　｜　口径年份 {p.get('口径年份')}　｜　参数来源：{e.get('param_src', '内置默认值')}")
    L.append("")
    L.append(f"损失总额 **{money(calc['total'])} 元**；对方责任 {st['other_share'] * 100:.0f}%，"
             f"我方责任 {st['fault'] * 100:.0f}%。")
    L.append("")
    L.append("| 序号 | 项目 | 金额（元） | 计算式 |")
    L.append("|---|---|---:|---|")
    for i, it in enumerate(calc["items"], 1):
        L.append(f"| {i} | {it['name']} | {money(it['amt'])} | {it['formula']} |")
    L.append(f"| | **合计** | **{money(calc['total'])}** | |")
    L.append("")
    L.append("## 一项一项怎么算的")
    L.append("")
    for i, it in enumerate(calc["items"], 1):
        L.append(f"### {i}. {it['name']}：{money(it['amt'])} 元")
        L.append("")
        L.append(f"- 算式：{it['formula']}")
        L.append(f"- 口径：{it['basis']}")
        L.append("")
    L.append("## 保险怎么赔的")
    L.append("")
    L.append("| 环节 | 金额（元） | 说明 |")
    L.append("|---|---:|---|")
    L.append(f"| 交强险医疗费用项 | {money(st['jq_med'])} | 限额 {money(p.get('交强险医疗费用限额'))}，"
             f"分项损失 {money(st['med_pool'])} |")
    L.append(f"| 交强险死亡伤残项 | {money(st['jq_dis'])} | 限额 {money(p.get('交强险死亡伤残限额'))}，"
             f"分项损失 {money(st['dis_pool'])} |")
    L.append(f"| 交强险合计 | {money(st['jq_total'])} | 有责时不分责任比例，限额内先赔 |")
    L.append(f"| 超出交强险部分 | {money(st['over'])} | 按责任比例分 |")
    L.append(f"| 商业三者险赔 | {money(st['com_pay'])} | 对方责任 {st['other_share'] * 100:.0f}%，"
             f"保额 {money(e['com'])}，免赔率 {e['ded']:g}% |")
    L.append(f"| 对方自付 | {money(st['other_pay'])} | 超过保额的部分 |")
    L.append(f"| 对方合计应赔 | {money(st['theirs'])} | |")
    L.append(f"| 我方自担 | {money(st['mine'])} | 超出交强险部分 × 我方责任 {st['fault'] * 100:.0f}% |")
    L.append("")
    L.append("## 关键参数")
    L.append("")
    L.append("| 参数 | 值 | 说明 |")
    L.append("|---|---:|---|")
    for name in ("口径年份", "城镇居民人均可支配收入", "农村居民人均可支配收入", "城镇居民人均消费支出",
                 "农村居民人均消费支出", "住院伙食补助标准", "营养费标准", "护理日工资", "误工日工资",
                 "交强险医疗费用限额", "交强险死亡伤残限额", "城乡统一赔偿标准"):
        L.append(f"| {name} | {p.get(name)} | {dict((n, nt) for n, v, u, nt in PARAM_ROWS).get(name, '')} |")
    L.append("")
    L.append("## 口径和没算的")
    L.append("")
    for t in [
        f"伤残系数：1 级 100%，每降一级减 10%，10 级 10%；多处伤残会叠加，填了「伤残系数」就按填的算。",
        f"残疾赔偿金年限：60 岁以下 20 年，60–74 岁逐年减 1（最多 19 年），75 岁以上 5 年。当前：{e['years_note']}。",
        f"误工费日工资：{e['wage_note']}。有工资流水和完税记录的，按实际减少的收入算更有利。",
        "交强险限额按 2020-09-19 新规：死亡伤残 180000、医疗 18000、财产损失 2000；对方无责时分别按 18000、1800、100。",
        "精神损害抚慰金按伤残等级区间取中值，实践中由法院酌定，不填金额时这只是建议值。",
        "被扶养人生活费：未成年人算到 18 岁；成年无劳动能力算 20 年，60 岁以上递减、75 岁以上 5 年；"
        "多人合计的年赔偿额不超过人均消费支出。",
        "不算的：后续治疗费、康复费、辅助器具费（除非填进「其他」）、车辆损失、车上人员险、工伤与交通事故的双赔问题、诉讼费和律师费。",
    ]:
        L.append(f"- {t}")
    L.append("")
    L.append(f"> {DISCLAIM}")
    return "\n".join(L)


def negotiate_md(e, p, calc, st, url=None):
    L = []
    L.append(f"# 协商要点 · {e['name']}")
    L.append("")
    L.append(f"测算总额 {money(calc['total'])} 元，对方应赔 {money(st['theirs'])} 元，"
             f"我方自担 {money(st['mine'])} 元。协商时按这个数起步，把争议项单独拎出来谈。")
    L.append("")
    L.append("## 一、容易吵起来的几项（按争议概率排）")
    L.append("")
    rows = [
        ("误工费",
         f"按 {e['lost'] or 0:g} 天 × {money(e['day_wage'])} 元算，共 {money(sum(i['amt'] for i in calc['items'] if i['key'] == 'lost'))} 元",
         "保险公司常按最低工资或当地平均工资打折，伤者主张按实际收入",
         "劳动合同、近 6–12 个月工资流水或个税记录、单位开的误工证明（写明扣发金额）、请假单、"
         "个体户给营业执照和经营流水"),
        ("护理费",
         f"按 {e['care'] or 0:g} 天 × {e['care_n']:g} 人 × {money(p.get('护理日工资'))} 元算",
         "家属护理算不算、按几人算、护理期多长",
         "出院医嘱或鉴定意见里的护理期和护理人数、家属误工证明；请护工的给护工发票和护理协议"),
        ("残疾赔偿金",
         f"按{'城镇' if e['urban'] else '农村'}标准 {e['years']} 年 × {e['coef'] * 100:.0f}%，共 "
         f"{money(sum(i['amt'] for i in calc['items'] if i['key'] == 'dis'))} 元",
         "伤残等级差一级差好几万；农村户籍能不能按城镇标准",
         "伤残等级鉴定意见书（起诉前单方委托的，对方常要求重新鉴定）、"
         "城镇标准的居住证/暂住证、连续一年以上的社保或个税记录、租房合同和房东证明"),
        ("精神损害抚慰金",
         f"建议 {money(sum(i['amt'] for i in calc['items'] if i['key'] == 'spirit'))} 元",
         "对方只肯给几千，法院按伤残等级和过错酌定",
         "伤残鉴定书；构成重伤、面部疤痕、影响婚育的，另附病历和照片"),
        ("被扶养人生活费",
         f"{money(sum(i['amt'] for i in calc['items'] if i['key'] == 'dep'))} 元",
         "成年被扶养人要有「无劳动能力又无生活来源」的证明；多个扶养人要按人数分摊",
         "户口本、出生证明、学校在读证明、残疾证或丧失劳动能力鉴定、村（居）委会的无收入证明"),
        ("责任比例",
         f"现在按我方 {st['fault'] * 100:.0f}%、对方 {st['other_share'] * 100:.0f}% 算",
         "认定书上的比例能不能推翻；机动车与非机动车、行人之间还有减轻责任的规定",
         "交通事故认定书、复核申请回执、行车记录仪和监控视频、现场照片"),
        ("医疗费的合理性",
         f"票据合计 {money(e['med'] or 0)} 元",
         "对方会质疑与事故无关的检查、非医保用药、过度治疗",
         "完整病历、出院小结、费用清单（逐项）、外购药处方；有既往病的说明关联性"),
    ]
    L.append("| 项目 | 我们的算法 | 常见争议 | 要准备的凭证 |")
    L.append("|---|---|---|---|")
    for a, b, c, d in rows:
        L.append(f"| {a} | {b} | {c} | {d} |")
    L.append("")
    L.append("## 二、凭证清单（按这个准备，缺的标出来）")
    L.append("")
    L.append("**事故和责任**")
    L.append("")
    for t in ["交通事故认定书（或事故证明）、复核结论", "驾驶证、行驶证、保险单（交强险 + 商业三者险）复印件",
              "现场照片、行车记录仪视频、监控调取回执", "报警记录、出警回执"]:
        L.append(f"- [ ] {t}")
    L.append("")
    L.append("**伤情和治疗**")
    L.append("")
    for t in ["门诊病历、住院病历、出院小结（盖医院章）", "医疗费票据原件、费用明细清单",
              "检查报告（CT、MRI、X 光）、手术记录", "医嘱单（护理人数、营养、休息期建议）",
              "外购药处方和发票", "转院、复查的记录"]:
        L.append(f"- [ ] {t}")
    L.append("")
    L.append("**伤残和误工**")
    L.append("")
    for t in ["伤残等级鉴定意见书（含护理期、营养期、误工期鉴定）", "鉴定费发票",
              "劳动合同、工资流水、个税记录", "单位误工证明（写明月收入、扣发金额、扣发期间）",
              "居住证 / 社保缴纳记录（主张城镇标准用）", "被扶养人的户口本、出生证明、在读证明"]:
        L.append(f"- [ ] {t}")
    L.append("")
    L.append("## 三、谈的时候注意")
    L.append("")
    for i, t in enumerate([
        f"先算总账再谈分项：总额 {money(calc['total'])} 元、对方应赔 {money(st['theirs'])} 元，别被拆成小项各个击破。",
        "交强险是「不分责任先赔」的：对方哪怕只负次责，交强险限额内也要全额赔，这一条最容易被保险公司含糊过去。",
        "超出交强险的部分才按责任比例分；对方保额不够的，差额要对方车主自己掏，别只盯着保险公司。",
        "调解协议写清「一次性了结」的范围：后续治疗费、二次手术费、伤残等级变化要不要保留，白纸黑字写下来。",
        "对认定书不服的，收到后 3 日内申请复核；伤残鉴定尽量在治疗终结后做，太早做的结论容易被推翻。",
        "别在没做伤残鉴定前签「一次性了结」：定了残可能差几万到几十万。",
    ], 1):
        L.append(f"{i}. {t}")
    L.append("")
    L.append(f"> {DISCLAIM} 协商不成可以起诉，诉讼时效一般 3 年，从知道权利被侵害之日起算。")
    return "\n".join(L)


# ---------- 命令 ----------

def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm")
    params = None
    if getattr(a, "params", None):
        params = hk.need_file(a.params, ".xlsx", ".xlsm")
    return f, read_book(f, params)


def context(a):
    f, d = load(a)
    e = derive(build(d), d["params"])
    e["param_src"] = d.get("param_src", "内置默认值")
    calc = compute(e, d["params"])
    st = settle(e, d["params"], calc)
    return f, d, e, calc, st


def head_lines(f, d, e, p):
    age = "" if e["age"] is None else f"{int(e['age'])} 岁"
    fault = "？" if e["fault"] is None else f"{e['fault']:g}%"
    print(f"读表：{f.name}（{d['info_sheet']}"
          + (f" / {d['cost_sheet']}" if d["cost_sheet"] else "")
          + (f" / {d['dep_sheet']}" if d["dep_sheet"] else "") + f"）　口径年份 {p.get('口径年份')}（{e['param_src']}）")
    print(f"伤者：{e['name']}，{age or '年龄没填'}，"
          f"{'城镇' if e['urban'] else '农村'}标准"
          + (f"，{e['level']} 级伤残（系数 {e['coef'] * 100:.0f}%）" if e["coef"] else "，未构成伤残")
          + f"，我方责任 {fault}")


def cmd_claim(a):
    f, d, e, calc, st = context(a)
    head_lines(f, d, e, d["params"])
    print(f"费用：医疗费 {money(e['med'])}（{e['med_src']}）、交通费 {money(e['traffic'])}"
          f"（{e['traffic_src']}）" + (f"、其他 {money(e['other'])}" if e["other"] else "")
          + f"；被扶养人 {len(e['deps'])} 人")

    print("\n分项：")
    rows = [[it["name"], money(it["amt"]), it["formula"]] for it in calc["items"]]
    rows.append(["合计", money(calc["total"]), ""])
    print_table(["项目", "金额（元）", "计算式"], rows)

    print("\n保险赔付：")
    print(f"  交强险　医疗费用项 {money(st['jq_med'])} / 限额 {money(d['params'].get('交强险医疗费用限额'))}"
          f"　死亡伤残项 {money(st['jq_dis'])} / 限额 {money(d['params'].get('交强险死亡伤残限额'))}"
          f"　合计 {money(st['jq_total'])}")
    print(f"  超出交强险 {money(st['over'])} × 对方责任 {st['other_share'] * 100:.0f}% = {money(st['com_base'])}；"
          f"商业三者险赔 {money(st['com_pay'])}（保额 {money(e['com'])}，免赔率 {e['ded']:g}%），"
          f"对方自付 {money(st['other_pay'])}")
    print(f"  我方自担 {money(st['mine'])}（超出交强险部分 × 我方责任 {st['fault'] * 100:.0f}%）")
    print(f"  对方合计应赔 {money(st['theirs'])}；校验 {money(st['theirs'])} + {money(st['mine'])} = "
          f"{money(st['check'])}（损失总额 {money(st['total'])}）")

    issues = audit(e, d["params"], d)
    nbad, nwarn = issue_counts(issues)
    if issues:
        print(f"\n数据问题：✘ {nbad} 条、⚠ {nwarn} 条（跑 check 看每条怎么改）")
        for i in [x for x in issues if x["lv"] == "✘"][:4]:
            print(f"  ✘ {i['where']}：{i['what']}")

    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xlsx = hk.new_path(outdir / "赔偿测算.xlsx")
    md1 = hk.new_path(outdir / "分项说明.md")
    md2 = hk.new_path(outdir / "协商要点.md")
    write_xlsx(xlsx, e, d["params"], calc, st, f.name)
    md1.write_text(detail_md(e, d["params"], calc, st, f.name), encoding="utf-8")
    md2.write_text(negotiate_md(e, d["params"], calc, st), encoding="utf-8")
    print("\n已生成：")
    print(f"  {xlsx}（分项测算、保险赔付、责任分摊、参数表 4 张表）")
    print(f"  {md1}（每项一行算式和口径）")
    print(f"  {md2}（争议项、凭证清单、谈的时候注意）")
    print("\n下一步：把「协商要点」里的凭证清单对一遍，缺的先补；参数表换成当地统计口径再算一遍更准。")
    print("\n" + DISCLAIM)
    return 0


def cmd_check(a):
    f, d, e, calc, st = context(a)
    head_lines(f, d, e, d["params"])
    issues = audit(e, d["params"], d)
    print()
    if not issues:
        print("没查出问题：责任比例、天数、伤残等级、金额都对得上。")
        return 0
    rows = [[i["lv"], i["where"], i["what"], i["how"]] for i in issues]
    print_table(["级别", "位置", "问题", "怎么改"], rows)
    nbad, nwarn = issue_counts(issues)
    print(f"\n汇总：✘ {nbad} 条必须改，⚠ {nwarn} 条留意")
    if nbad:
        print("✘ 的先改：责任比例、天数、伤残等级错一个，整张测算就废了。")
    else:
        print("只有提醒项：不影响出数，但凭证和鉴定材料对不上，协商时会被扣。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    wb = Workbook()

    ws = wb.active
    ws.title = "事故信息"
    ws["A1"] = "事故要素（B 列填值；不确定的留空，check 会提示缺什么）"
    ws["A1"].font = Font(bold=True, size=12)
    ws.merge_cells("A1:C1")
    ws.append([])
    ws.append(["项目", "内容", "说明"])
    for c in ws[3]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
    data = [
        ("伤者姓名", "张三", "填谁受影响，出文件时用"),
        ("年龄", 30, "周岁；算残疾赔偿金年限（60 岁以下 20 年）"),
        ("户籍类型", "城镇", "城镇 / 农村；城乡标准已统一的地方不影响"),
        ("常住地", "城镇", "经常居住地，农村户籍在城镇连续住满一年的按城镇标准"),
        ("事故日期", "2026-09-12", "认定书上的日期"),
        ("我方责任比例", "70%", "伤者自己负的责任；填 70 或 70% 都行，对方就是 30%"),
        ("住院天数", 20, "出院小结上的实际住院天数"),
        ("误工天数", 90, "医院的休息证明或误工期鉴定"),
        ("护理天数", 20, "住院期间需要护理的天数"),
        ("护理人数", 1, "医嘱写了几人护理"),
        ("营养天数", 20, "不填按住院天数算"),
        ("伤残等级", "十级", "1–10 级；不构成伤残填「无」"),
        ("月收入", None, "有就填，误工费按月收入÷30 算日工资；没填用参数表的日工资"),
        ("精神损害抚慰金", None, "留空按伤残等级区间取中值"),
        ("交强险", "有", "对方车辆有没有交强险"),
        ("商业三者险保额", 1000000, "对方保单上的保额，没买填 0"),
        ("绝对免赔率", 0, "保单约定的免赔率，一般 0"),
    ]
    r = 4
    for name, val, note in data:
        ws.cell(r, 1, name)
        if val is not None:
            ws.cell(r, 2, val)
        ws.cell(r, 3, note)
        r += 1
    for j, w in enumerate([22, 20, 62], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws = wb.create_sheet("费用明细")
    ws.append(["类别", "项目", "金额（元）", "凭证"])
    for c in ws[1]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        c.alignment = Alignment(horizontal="center")
    costs = [
        ("医疗费", "住院费（手术、床位、治疗）", 32000, "住院费用清单"),
        ("医疗费", "门诊及复查", 12000, "门诊票据"),
        ("医疗费", "药品和外购药", 6000, "处方 + 发票"),
        ("交通费", "就医打车、家属往返", 1500, "打车票、油费记录"),
        ("其他", "伤残鉴定费", 0, "鉴定费发票"),
    ]
    for row in costs:
        ws.append(list(row))
    for j, w in enumerate([12, 34, 14, 30], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws = wb.create_sheet("被扶养人")
    ws.append(["姓名", "关系", "年龄", "共同扶养人数", "备注"])
    for c in ws[1]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        c.alignment = Alignment(horizontal="center")
    for j, w in enumerate([12, 12, 10, 16, 40], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    xlsx = hk.new_path(outdir / "事故信息.xlsx")
    wb.save(str(xlsx))
    print(f"已存：{xlsx}（3 张表：事故信息、费用明细、被扶养人）")
    print("这份示例对应一个具体案子，方便手算核对：")
    print("  30 岁、城镇、十级伤残、伤者负 70% 责任、医疗费 5 万、住院 20 天、误工 90 天、护理 20 天")
    print("  按默认参数：残疾赔偿金 54000×20×10% = 108000，交强险医疗项赔满 18000，")
    print("  死亡伤残项 134500 在 180000 限额内全额赔，超出交强险的 35000 按对方 30% 赔 10500。")
    print("  被扶养人表留空；有未成年子女或年迈父母的，一行一个人填上。")
    print("\n接着跑：claim 事故信息.xlsx　→　check 事故信息.xlsx")
    return 0


def doctor():
    import platform
    print(f"Python {sys.version.split()[0]}（{platform.system()} {platform.release()}）")
    ok = True
    try:
        import openpyxl
        from openpyxl import Workbook
        Workbook()
        print(f"openpyxl {openpyxl.__version__}：能读事故表和费用明细，能写测算 Excel")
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
    p = default_params()
    print(f"默认参数口径年份：{p.get('口径年份')}（城镇人均可支配收入 {money(p.get('城镇居民人均可支配收入'))} 元/年，"
          f"交强险限额 医疗 {money(p.get('交强险医疗费用限额'))} / 死亡伤残 {money(p.get('交强险死亡伤残限额'))}）")
    print("参数表在测算 Excel 的第 4 张表里，改了可以 --params 传回来重算。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺东西，先按上面的提示处理。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="tc.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.ROOT = Path(__file__).resolve().parent.parent   # find / list 读同目录的 references/routes.json
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("claim", help="算赔偿分项、交强险和商业险赔付、责任分摊，出三个文件")
    c.add_argument("file")
    c.add_argument("--params", help="改过的参数表（参数表页另存的 xlsx）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="查数据：责任比例、天数、伤残等级、金额、缺项")
    c.add_argument("file")
    c.add_argument("--params")

    c = s.add_parser("sample", help="造一份示例事故信息表（十级伤残、30 岁城镇、7:3、医疗费 5 万）")
    c.add_argument("--out-dir", help="存到哪个目录（默认当前目录）")

    return hk.run(p, {"claim": cmd_claim, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
