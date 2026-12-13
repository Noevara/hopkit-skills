"""游戏数值平衡表：读数值配置（等级/升级经验/属性上限、掉落表、每日产出、每日消耗），
按目标等级和期望天数反推经验曲线（一次/二次/指数），算每级所需经验、累计经验和到达天数，
核对经验单调递增、相邻等级属性成长跳跃、每种掉落分组掉率合计=1、单次掉率上限、
货币与道具的产出消耗差额（通胀/紧缩）；出数值平衡表、掉落与经济、异常与建议三份 Excel。
全部在本机算，不联网、不调模型。"""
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

D = Decimal
CENT = D("0.01")

TOL_RATE = D("0.005")          # 掉率合计允许的误差
DEFAULT_JUMP = D("0.30")       # 相邻等级属性跳跃超过 30% 标异常
DEFAULT_CAP = D("0.50")        # 单次掉率上限
DEFAULT_FLOW = D("0.20")       # 货币净流入率超过 ±20% 算通胀/紧缩
DEFAULT_DAYS = D("30")         # 期望天数
DEFAULT_EXP_DAY = D("5000")    # 每日经验产出（产出表里没写经验时用）
DEFAULT_GROWTH = D("1.12")     # 指数曲线的公比
MAX_LEVEL = 300                # 等级上限校验，防止把年份当等级

# ---------- 表头 ----------

ALIASES = {
    "level": {
        "level": ("等级", "级别", "级数", "等级lv", "lv", "level", "级"),
        "exp": ("升到下一级所需经验", "升级所需经验", "所需经验", "升级经验", "下一级经验",
                "经验需求", "经验", "经验值", "exp"),
        "hp": ("生命上限", "生命值", "最大生命", "生命", "血量", "hp", "maxhp"),
        "atk": ("攻击上限", "攻击力", "攻击值", "攻击", "atk"),
        "def": ("防御上限", "防御力", "防御值", "防御", "def"),
    },
    "drop": {
        "monster": ("怪物名称", "怪物", "怪物名", "掉落来源", "来源", "关卡", "boss", "对象", "怪"),
        "item": ("道具名称", "道具", "掉落道具", "掉落物", "物品", "装备", "材料"),
        "rate": ("掉率", "掉落概率", "掉落率", "概率", "rate", "drop"),
    },
    "prod": {
        "kind": ("资源类型", "货币类型", "类型", "类别"),
        "item": ("项目", "名称", "道具", "物品", "资源", "产出项"),
        "amount": ("每日产出", "每日产量", "日产出", "每天产出", "产出", "每日数量", "数量"),
    },
    "cons": {
        "kind": ("资源类型", "货币类型", "类型", "类别"),
        "item": ("项目", "名称", "道具", "物品", "资源", "消耗项"),
        "amount": ("每日消耗", "日消耗", "每天消耗", "每日支出", "消耗", "每日数量", "数量"),
    },
}
ORDER = {
    "level": ["level", "exp", "hp", "atk", "def"],
    "drop": ["monster", "item", "rate"],
    "prod": ["kind", "item", "amount"],
    "cons": ["kind", "item", "amount"],
}
REQ = {
    "level": ("level", "exp"),
    "drop": ("monster", "item", "rate"),
    "prod": ("item", "amount"),
    "cons": ("item", "amount"),
}
ROLE_CN = {"level": "等级表", "drop": "掉落表", "prod": "产出表", "cons": "消耗表"}
NAME_HINT = (("掉落", "drop"), ("掉率", "drop"), ("产出", "prod"), ("收益", "prod"),
             ("消耗", "cons"), ("支出", "cons"), ("等级", "level"), ("成长", "level"),
             ("升级", "level"))

MONEY_WORDS = ("货币", "金币", "钻石", "点券", "元宝", "银币", "绑定币", "流通币")
ITEM_WORDS = ("道具", "物品", "材料", "装备", "消耗品", "资源")


def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s　]+", "", s)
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


def find_header(rows, role, limit=12):
    best = (-1, None, {})
    for i, r in enumerate(rows[:limit]):
        cols = detect_columns(r, ALIASES[role], ORDER[role])
        if not all(k in cols for k in REQ[role]):
            continue
        sc = len(cols)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2], best[0]


def name_role(name):
    n = norm(name)
    for key, role in NAME_HINT:
        if key in n:
            return role
    return None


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


# ---------- 数字 ----------

NUM_RE = re.compile(r"^[+-]?\d{1,3}(?:,\d{3})*(?:\.\d+)?$|^[+-]?\d+(?:\.\d+)?$")


def parse_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return D(str(v))
    s = str(v).strip().replace("，", ",").replace(" ", "")
    if not s:
        return None
    s = s.replace(",", "")
    if not NUM_RE.match(s):
        return None
    try:
        return D(s)
    except InvalidOperation:
        return None


def parse_level(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, int):
        return v
    if isinstance(v, float):
        return int(v) if float(v).is_integer() else None
    s = str(v).strip().upper()
    if not s:
        return None
    s = s.replace("LV", "").replace("LV.", "").replace("级", "").replace(" ", "")
    if re.fullmatch(r"\d{1,4}", s):
        n = int(s)
        return n if 0 < n <= MAX_LEVEL else None
    return None


def parse_rate(v):
    """返回 (值, 说明)。1 以上不超过 100 的按百分数读；写了 % 的一律除以 100。"""
    if v is None or isinstance(v, bool):
        return None, ""
    if isinstance(v, (int, float)):
        x = D(str(v))
        if 0 < x <= 1:
            return x, ""
        if 1 < x <= 100:
            return x / 100, f"{v} 大于 1，按百分数读（{x}%）"
        return x, ""
    s = str(v).strip().replace(" ", "")
    if not s:
        return None, ""
    pct = "%" in s or "％" in s
    s2 = s.replace("%", "").replace("％", "")
    try:
        x = D(s2)
    except InvalidOperation:
        return None, f"认不出：{s}"
    if pct:
        return x / 100, ""
    if x == 0:
        return x, ""
    if 0 < x <= 1:
        return x, ""
    if 1 < x <= 100:
        return x / 100, f"{s} 大于 1，按百分数读（{x}%）"
    return x, ""


def parse_kind(v, item):
    s = norm(v)
    if s:
        for w in MONEY_WORDS:
            if w in s:
                return "货币", ""
        for w in ITEM_WORDS:
            if w in s:
                return "道具", ""
        return "道具", f"类型「{v}」不认，按道具算"
    t = norm(item)
    for w in MONEY_WORDS:
        if w in t:
            return "货币", "没写类型，按名称猜成货币"
    return "道具", ""


# ---------- 解析 ----------

def read_levels(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        head = str(g("level") or "").strip()
        if head.startswith(("合计", "小计", "总计")):
            continue
        out.append({
            "row": i + 1,
            "level": parse_level(g("level")),
            "raw_level": head,
            "exp": parse_num(g("exp")),
            "raw_exp": g("exp"),
            "hp": parse_num(g("hp")),
            "atk": parse_num(g("atk")),
            "def": parse_num(g("def")),
        })
    return out


def read_drops(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        mon = str(g("monster") or "").strip()
        if mon.startswith(("合计", "小计", "总计")):
            continue
        rate, note = parse_rate(g("rate"))
        out.append({
            "row": i + 1,
            "monster": mon,
            "item": str(g("item") or "").strip(),
            "rate": rate,
            "raw_rate": g("rate"),
            "note": note,
        })
    return out


def read_flows(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        item = str(g("item") or "").strip()
        if item.startswith(("合计", "小计", "总计")):
            continue
        kind, note = parse_kind(g("kind"), item)
        out.append({
            "row": i + 1,
            "kind": kind,
            "item": item,
            "amount": parse_num(g("amount")),
            "raw_amount": g("amount"),
            "note": note,
        })
    return out


def read_config(f, sheet=None):
    book = open_book(f, sheet)
    found = {}
    for name, rows in book:
        hint = name_role(name)
        role = hint
        if role is None:
            best = (-1, None, None, {})
            for r in ("level", "drop", "prod", "cons"):
                hrow, cols, sc = find_header(rows, r)
                if hrow is not None and sc > best[0]:
                    best = (sc, r, hrow, cols)
            if best[1] is None:
                continue
            role = best[1]
            hrow, cols = best[2], best[3]
        else:
            hrow, cols, _ = find_header(rows, role)
            if hrow is None:
                continue
        if role in found:
            continue
        found[role] = {"sheet": name, "rows": rows, "hrow": hrow, "cols": cols}
    if "level" not in found:
        raise hk.UserError("没找到等级表：有一张表要带「等级」和「升到下一级所需经验」两列；"
                           "表头放在前几行，别合并单元格。先跑 sample 看看表该怎么填")
    return book, found


# ---------- 经验曲线 ----------

CURVE_ALIAS = {
    "linear": ("linear", "一次", "直线", "线性", "等差", "1"),
    "quad": ("quad", "quadratic", "二次", "平方", "抛物线", "2"),
    "exp": ("exp", "exponential", "指数", "等比", "复利", "3"),
}
CURVE_CN = {"linear": "一次（等差）", "quad": "二次（平方）", "exp": "指数（等比）"}


def parse_curve(s):
    t = norm(s)
    for k, aliases in CURVE_ALIAS.items():
        if t in aliases:
            return k
    raise hk.UserError(f"--curve 只能写 一次 / 二次 / 指数（或 linear / quad / exp）：{s}")


def build_curve(target, days, exp_day, shape, growth):
    """按曲线形状算出每级所需经验，再整体缩放到「目标等级耗时 = 期望天数」。"""
    n = target - 1
    if n <= 0:
        raise hk.UserError(f"目标等级要大于 1：{target}")
    if shape == "exp" and growth <= 1:
        raise hk.UserError(f"指数曲线的公比要大于 1：{growth}")
    w = []
    for i in range(1, n + 1):
        if shape == "linear":
            w.append(D(i))
        elif shape == "quad":
            w.append(D(i) * D(i))
        else:
            w.append(growth ** (i - 1))
    total_w = sum(w)
    total = days * exp_day
    a = total / total_w
    rows, cum = [], D(0)
    for i in range(1, n + 1):
        e = a * w[i - 1]
        cum += e
        rows.append({"level": i, "exp": e, "cum": cum, "days": cum / exp_day})
    return {"shape": shape, "target": target, "days": days, "exp_day": exp_day,
            "growth": growth, "coef": a, "total": total, "rows": rows}


# ---------- 检查 ----------

def analyze(levels, drops, prod, cons, opt):
    problems = []

    def add(lv, where, what, fix):
        problems.append({"lv": lv, "where": where, "what": what, "fix": fix})

    # --- 等级 ---
    seen, uniq, dups = {}, [], []
    for r in levels:
        if r["level"] is None:
            add("✘", f"第 {r['row']} 行", f"等级认不出：{r['raw_level'] or '（空）'}",
                "填 1、2、8 这样的整数，也可以写「Lv8」「8级」")
            continue
        if r["level"] in seen:
            dups.append(r)
            add("✘", f"第 {r['row']} 行", f"等级 {r['level']} 重复（第一次在第 {seen[r['level']]['row']} 行）",
                "同一等级只能有一行；重复的一般是复制行没改等级，删掉或改成真正缺的那级")
            continue
        seen[r["level"]] = r
        uniq.append(r)
    uniq.sort(key=lambda x: x["level"])

    lo = uniq[0]["level"] if uniq else 0
    hi = uniq[-1]["level"] if uniq else 0
    have = {x["level"] for x in uniq}
    if uniq and hi - lo + 1 <= MAX_LEVEL:
        for lv in range(lo, hi + 1):
            if lv not in have:
                add("⚠", f"等级 {lv}", f"等级缺失：{lo}–{hi} 之间没有 {lv} 级",
                    "补上这一级，或者确认本来就是跳级；缺级会让属性增长看起来突然变大")

    for r in uniq:
        if r["exp"] is None:
            add("⚠", f"等级 {r['level']}", f"升级经验认不出或为空：{r['raw_exp'] if r['raw_exp'] is not None else '（空）'}",
                "填数字（秒数/点数都行）；这一级的经验曲线是对不上的")
        elif r["exp"] < 0:
            add("✘", f"等级 {r['level']}", f"升级经验是负数（{num(r['exp'], 0)}）", "改成 0 或正数")

    prev = None
    for r in uniq:
        if prev is not None and r["exp"] is not None and prev["exp"] is not None:
            if r["exp"] <= prev["exp"]:
                tag = "相等" if r["exp"] == prev["exp"] else "变小"
                add("✘", f"等级 {r['level']}（第 {r['row']} 行）",
                    f"经验不单调：Lv{prev['level']} 要 {num(prev['exp'], 0)}，"
                    f"Lv{r['level']} 反而{tag}到 {num(r['exp'], 0)}",
                    f"Lv{r['level']} 的经验至少要高于 Lv{prev['level']}；"
                    "倒挂会让玩家卡在低等级刷经验")
        prev = r

    # --- 属性成长 ---
    jump = opt["jump"]
    for i, r in enumerate(uniq):
        r["g"] = {}
        if i == 0:
            continue
        p = uniq[i - 1]
        gap = r["level"] - p["level"]
        for k, cn in (("hp", "生命"), ("atk", "攻击"), ("def", "防御")):
            a, b = p.get(k), r.get(k)
            if a is None or b is None:
                if b is not None:
                    add("·", f"等级 {r['level']}", f"{cn}上限不完整，这一级环比算不了",
                        "生命、攻击、防御三列都填上，属性成长才核对得全")
                r["g"][k] = None
                continue
            if a == 0:
                r["g"][k] = None
                continue
            g = (b - a) / a
            r["g"][k] = g
            where = f"等级 {r['level']}（第 {r['row']} 行）"
            span = f"跨 {gap} 级，" if gap > 1 else ""
            if g > jump:
                add("⚠", where, f"{span}{cn}从 {num(a, 0)} 涨到 {num(b, 0)}，一次涨了 {pct(g)}（阈值 {pct(jump, 0)}）",
                    f"把这一级的{cn}压到 {num(a * (1 + jump), 0)} 以内，或者把多出来的摊到前后几级")
            elif g < 0:
                add("⚠", where, f"{span}{cn}从 {num(a, 0)} 降到 {num(b, 0)}（{pct(g)}）",
                    "属性倒退一般是填错了；确实要削弱就写进版本说明，别让玩家以为升级变弱")

    # --- 掉落 ---
    groups = {}
    for d in drops:
        key = d["monster"] or "（没写怪物）"
        g = groups.setdefault(key, {"rows": [], "sum": D(0), "bad": []})
        g["rows"].append(d)
        if d["rate"] is None:
            g["bad"].append(d)
        else:
            g["sum"] += d["rate"]
    cap = opt["cap"]
    for name, g in groups.items():
        total = g["sum"]
        if not g["bad"]:
            if total > 1 + TOL_RATE:
                add("✘", f"掉落组「{name}」", f"掉率合计 {pct(total)}，超过 100%",
                    f"把包里某个道具降 {pct(total - 1)}；合计超过 100% 等于必掉两件")
            elif total < 1 - TOL_RATE:
                add("✘", f"掉落组「{name}」", f"掉率合计 {pct(total)}，不到 100%",
                    f"差 {pct(1 - total)}；补到掉率最低的那个道具上，或者加一项「谢谢参与」")
        for d in g["rows"]:
            where = f"第 {d['row']} 行"
            if d["rate"] is None:
                add("✘", where, f"{name} / {d['item'] or '（没写道具）'} 的掉率认不出："
                                f"{d['raw_rate'] if d['raw_rate'] is not None else '（空）'}",
                    "填 0.35 或 35%，别写「三成」「较高」")
                continue
            if d["rate"] < 0:
                add("✘", where, f"{name} / {d['item']} 掉率是负数（{pct(d['rate'])}）",
                    "掉率不能为负；扣掉落要用单独的逻辑，别在这里写负数")
            elif d["rate"] > 1:
                add("✘", where, f"{name} / {d['item']} 掉率 {pct(d['rate'])}，超过 100%",
                    "按百分数写 35% 或 0.35；超过 1 的会当成 100% 以上")
            elif d["rate"] > cap:
                add("⚠", where, f"{name} / {d['item']} 单次掉率 {pct(d['rate'])}，超过上限 {pct(cap, 0)}",
                    f"拆成主掉落 {pct(cap, 0)} + 次级掉落 {pct(d['rate'] - cap)}，或者改成必掉但数量 1 个")
            r = d["rate"]
            if r == 0:
                add("·", where, f"{name} / {d['item']} 掉率是 0", "确认是占位还是真不掉；占位的删掉")

    # --- 经济 ---
    money_p = [x for x in prod if x["kind"] == "货币"]
    money_c = [x for x in cons if x["kind"] == "货币"]
    mp = sum((x["amount"] or D(0) for x in money_p), D(0))
    mc = sum((x["amount"] or D(0) for x in money_c), D(0))
    for x in prod + cons:
        if x["amount"] is None:
            add("⚠", f"第 {x['row']} 行", f"{x['item'] or '（没写项目）'} 的数量认不出："
                                       f"{x['raw_amount'] if x['raw_amount'] is not None else '（空）'}",
                "填每日数量（数字）；这一项不计入产出消耗合计")
        elif x["amount"] < 0:
            add("✘", f"第 {x['row']} 行", f"{x['item']} 的每日数量是负数（{num(x['amount'], 0)}）",
                "每日数量写正数；产出和消耗分两张表")
    net = mp - mc
    flow = opt["flow"]
    if mp == 0 and mc == 0:
        rate = None
        add("·", "经济", "产出、消耗表里都没有货币项，货币净流入算不了", "至少给货币一行")
    elif mc == 0:
        rate = None
        add("⚠", "经济", f"货币只有产出（每日 {num(mp, 0)}），没有消耗",
            "加日常消耗（修理、体力、手续费），不然货币只会越积越多")
    else:
        rate = net / mc
        if rate > flow:
            add("⚠", "经济", f"货币净流入过大：每日产出 {num(mp, 0)}，消耗 {num(mc, 0)}，"
                             f"净流入 {num(net, 0)}（+{pct(rate)}，阈值 {pct(flow, 0)}）",
                f"把每日消耗提到 {num(mp, 0)}（多 {num(net, 0)}），或者产出降到 {num(mc, 0)}；"
                "长期净流入会让货币通胀、商店定价失效")
        elif rate < -flow:
            add("⚠", "经济", f"货币净流出过大：每日产出 {num(mp, 0)}，消耗 {num(mc, 0)}，"
                             f"净流出 {num(-net, 0)}（{pct(rate)}，阈值 {-flow * 100:.0f}%）",
                f"把产出提到 {num(mc, 0)}，或者消耗降到 {num(mp, 0)}；长期净流出玩家会卡进度")
        else:
            add("·", "经济", f"货币净流入 {num(net, 0)}（{pct(rate)}），在 ±{pct(flow, 0)} 以内，算平衡",
                "不用改")

    items = {}
    for x in prod:
        if x["kind"] == "货币":
            continue
        items.setdefault(x["item"], {"p": D(0), "c": D(0), "rows": []})["p"] += (x["amount"] or D(0))
    for x in cons:
        if x["kind"] == "货币":
            continue
        items.setdefault(x["item"], {"p": D(0), "c": D(0), "rows": []})["c"] += (x["amount"] or D(0))
    for name, v in items.items():
        diff = v["p"] - v["c"]
        v["diff"] = diff
        if v["p"] > 0 and v["c"] == 0:
            v["judge"] = "只产出不消耗"
            add("⚠", f"道具「{name}」", f"每日产出 {num(v['p'], 0)}，没有消耗，会一直堆积",
                "加回收/合成/兑换的消耗口，或者降低产出")
        elif v["c"] > 0 and v["p"] == 0:
            v["judge"] = "只消耗无产出"
            add("⚠", f"道具「{name}」", f"每日消耗 {num(v['c'], 0)}，没有产出口，会断供",
                "补掉落或商店产出，或者降低消耗")
        elif diff > 0:
            v["judge"] = "堆积"
            add("·", f"道具「{name}」", f"每日净积压 {num(diff, 0)}", "积压速度慢可以先不管，攒多了一起回收")
        elif diff < 0:
            v["judge"] = "缺口"
            add("·", f"道具「{name}」", f"每日缺口 {num(-diff, 0)}", "缺口要靠存量或活动补，注意别断")
        else:
            v["judge"] = "平衡"

    order = {"✘": 0, "⚠": 1, "·": 2}
    problems.sort(key=lambda p: order[p["lv"]])
    return {
        "levels": uniq, "dups": dups, "drops": drops, "groups": groups,
        "money": {"prod": mp, "cons": mc, "net": net, "rate": rate},
        "items": items, "problems": problems,
        "counts": {k: sum(1 for p in problems if p["lv"] == k) for k in ("✘", "⚠", "·")},
        "n_levels": len(uniq), "n_drops": len(drops), "n_prod": len(prod), "n_cons": len(cons),
    }


# ---------- 建议 ----------

def suggest(res, curve, opt):
    out = []
    if curve:
        rows = curve["rows"]
        by_lv = {r["level"]: r for r in rows}
        table_total = sum((r["exp"] or D(0)) for r in res["levels"] if r["level"] < curve["target"])
        if table_total > 0:
            ratio = table_total / curve["total"]
            if ratio > 1.2:
                out.append(("经验曲线", f"表里升到 Lv{curve['target']} 要 {num(table_total, 0)} 经验，"
                                     f"反推只要 {num(curve['total'], 0)}（{pct(ratio)}）",
                            f"整体偏慢：把每级经验乘 {1 / ratio:.2f}，或者把每日经验产出提到 "
                            f"{num(curve['exp_day'] * ratio, 0)}"))
            elif ratio < 0.8:
                out.append(("经验曲线", f"表里只要 {num(table_total, 0)}，反推要 {num(curve['total'], 0)}"
                                     f"（{pct(ratio)}）", f"整体偏快：把每级经验乘 {1 / ratio:.2f}，"
                                                          "或者降低每日经验产出"))
            else:
                out.append(("经验曲线", f"表里 {num(table_total, 0)}，反推 {num(curve['total'], 0)}"
                                     f"（{pct(ratio)}），节奏基本对得上", "不用动曲线，只修异常点"))
        bad = [r for r in res["levels"] if r["level"] in by_lv and r["exp"] is not None]
        for r in bad[:3]:
            c = by_lv[r["level"]]["exp"]
            if c > 0 and r["exp"] > c * 2:
                out.append(("经验曲线", f"Lv{r['level']} 表内 {num(r['exp'], 0)}，反推只要 {num(c, 0)}",
                            f"这一级是卡点：降到 {num(c, 0)} 左右，或者把上一级降下来平滑过渡"))
    for name, g in res["groups"].items():
        total = g["sum"]
        if not g["rows"] or g["bad"]:
            continue
        if total > 1 + TOL_RATE or total < 1 - TOL_RATE:
            top = max(g["rows"], key=lambda d: d["rate"] or D(0))
            delta = D(1) - total
            new = (top["rate"] or D(0)) + delta
            if new < 0:
                out.append(("掉率", f"「{name}」合计 {pct(total)}，最大的道具降不到 0 就补不回来",
                            "重做这一组的掉落，别指望局部加减"))
            else:
                out.append(("掉率", f"「{name}」合计 {pct(total)}，差 {pct(delta)}",
                            f"把 {top['item']} 从 {pct(top['rate'])} 改成 {pct(new)}，"
                            "其余不动，合计正好 100%"))
    m = res["money"]
    if m["rate"] is not None and abs(m["rate"]) > opt["flow"]:
        if m["rate"] > 0:
            out.append(("经济", f"货币日净流入 {num(m['net'], 0)}（+{pct(m['rate'])}）",
                        f"把每日消耗从 {num(m['cons'], 0)} 提到 {num(m['prod'], 0)}，"
                        f"或者每天砍掉 {num(m['net'], 0)} 产出"))
        else:
            out.append(("经济", f"货币日净流出 {num(-m['net'], 0)}（{pct(m['rate'])}）",
                        f"把每日产出从 {num(m['prod'], 0)} 提到 {num(m['cons'], 0)}"))
    for name, v in res["items"].items():
        if v["judge"] == "只产出不消耗":
            out.append(("经济", f"{name} 每天产出 {num(v['p'], 0)}，没有消耗口",
                        f"加一个每天吃 {num(v['p'], 0)} 的消耗（合成、兑换、修理），或者产出减半"))
        elif v["judge"] == "只消耗无产出":
            out.append(("经济", f"{name} 每天要 {num(v['c'], 0)}，没有产出",
                        f"补一条每日产出 {num(v['c'], 0)}，或者把消耗降到已有的掉落量"))
    return out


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


def num(x, nd=2):
    if x is None:
        return "—"
    q = x.quantize(D("1." + "0" * nd) if nd else D("1"), rounding=ROUND_HALF_UP)
    return f"{q:,}"


def pct(x, nd=2):
    if x is None:
        return "—"
    return f"{float(x) * 100:.{nd}f}%"


# ---------- Excel ----------

def _styles():
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    return {
        "head_fill": PatternFill("solid", fgColor="DCE6F1"),
        "red": PatternFill("solid", fgColor="FFC7CE"),
        "yellow": PatternFill("solid", fgColor="FFEB9C"),
        "green": PatternFill("solid", fgColor="E2EFDA"),
        "box": Border(left=Side(style="thin", color="B0B0B0"), right=Side(style="thin", color="B0B0B0"),
                      top=Side(style="thin", color="B0B0B0"), bottom=Side(style="thin", color="B0B0B0")),
        "center": Alignment(horizontal="center", vertical="center"),
        "wrap": Alignment(vertical="top", wrap_text=True),
        "Font": Font,
    }


def _head(ws, row, head, st):
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = st["Font"](bold=True)
        c.fill = st["head_fill"]
        c.alignment = st["center"]
        c.border = st["box"]


def build_balance(out, res, curve, meta):
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter
    st = _styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "等级曲线"
    ws.append([f"等级曲线（反推方式：{CURVE_CN[curve['shape']]}；目标 Lv{curve['target']}，"
               f"期望 {num(curve['days'], 0)} 天，每日经验 {num(curve['exp_day'], 0)}）"])
    ws["A1"].font = st["Font"](bold=True, size=12)
    ws.append([meta["note"]])
    head = ["等级", "表内升级经验", "反推升级经验", "反推÷表内", "累计经验（反推）",
            "累计天数", "生命上限", "攻击上限", "防御上限", "判定"]
    ws.append(head)
    _head(ws, 3, head, st)
    by_lv = {r["level"]: r for r in curve["rows"]}
    rows = []
    for r in res["levels"]:
        c = by_lv.get(r["level"])
        exp_curve = c["exp"] if c else None
        ratio = (r["exp"] / exp_curve) if (r["exp"] is not None and exp_curve) else None
        judge = ""
        if ratio is not None:
            if ratio > 2:
                judge = "偏慢（卡点）"
            elif ratio < 0.5:
                judge = "偏快（送经验）"
        rows.append([r["level"], r["exp"], exp_curve, ratio,
                     c["cum"] if c else None, c["days"] if c else None,
                     r["hp"], r["atk"], r["def"], judge])
    r0 = 4
    for i, row in enumerate(rows):
        for j, v in enumerate(row, 1):
            cell = ws.cell(r0 + i, j, float(v) if isinstance(v, Decimal) else v)
            cell.border = st["box"]
            if j == 4 and v is not None:
                cell.number_format = "0.00"
            if j == 6 and v is not None:
                cell.number_format = "0.0"
            if j in (2, 3, 5) and v is not None:
                cell.number_format = "#,##0.00"
            if j in (7, 8, 9) and v is not None:
                cell.number_format = "#,##0"
        if row[9].startswith("偏慢"):
            for j in range(1, len(head) + 1):
                ws.cell(r0 + i, j).fill = st["yellow"]
    tot = r0 + len(rows)
    ws.cell(tot, 1, "合计").font = st["Font"](bold=True)
    ws.cell(tot, 2, float(sum((r["exp"] or D(0)) for r in res["levels"] if r["level"] < curve["target"])))
    ws.cell(tot, 3, float(curve["total"]))
    for j in range(1, len(head) + 1):
        ws.cell(tot, j).font = st["Font"](bold=True)
        ws.cell(tot, j).fill = st["green"]
        ws.cell(tot, j).border = st["box"]
    for j, w in enumerate([8, 14, 14, 11, 16, 11, 12, 12, 12, 15], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "B4"

    ws2 = wb.create_sheet("属性成长")
    head2 = ["等级", "生命上限", "生命环比", "攻击上限", "攻击环比", "防御上限", "防御环比", "判定"]
    ws2.append(head2)
    _head(ws2, 1, head2, st)
    for i, r in enumerate(res["levels"], 2):
        g = r.get("g", {})
        bad = [cn for k, cn in (("hp", "生命"), ("atk", "攻击"), ("def", "防御"))
               if g.get(k) is not None and g[k] > meta["jump"]]
        row = [r["level"], r["hp"], g.get("hp"), r["atk"], g.get("atk"), r["def"], g.get("def"),
               ("跳跃：" + "、".join(bad)) if bad else ""]
        for j, v in enumerate(row, 1):
            cell = ws2.cell(i, j, float(v) if isinstance(v, Decimal) else v)
            cell.border = st["box"]
            if j in (3, 5, 7) and v is not None:
                cell.number_format = "0.0%"
            if j in (2, 4, 6) and v is not None:
                cell.number_format = "#,##0"
        if bad:
            for j in range(1, len(head2) + 1):
                ws2.cell(i, j).fill = st["yellow"]
    for j, w in enumerate([8, 12, 10, 12, 10, 12, 10, 18], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    wb.save(str(out))
    return len(rows) + len(res["levels"])


def build_econ(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter
    st = _styles()
    wb = Workbook()

    ws = wb.active
    ws.title = "掉率"
    head = ["怪物", "道具", "掉率", "组内合计", "单次上限", "问题"]
    ws.append(head)
    _head(ws, 1, head, st)
    r = 2
    for name, g in res["groups"].items():
        total = g["sum"]
        for d in g["rows"]:
            prob = []
            if d["rate"] is None:
                prob.append("掉率认不出")
            else:
                if d["rate"] < 0:
                    prob.append("负数")
                if d["rate"] > 1:
                    prob.append("超过 100%")
                elif d["rate"] > meta["cap"]:
                    prob.append(f"超过单次上限 {pct(meta['cap'], 0)}")
            if total > 1 + TOL_RATE:
                prob.append("组合计超 100%")
            elif total < 1 - TOL_RATE:
                prob.append("组合计不到 100%")
            row = [name, d["item"], d["rate"], total, meta["cap"], "；".join(prob)]
            for j, v in enumerate(row, 1):
                cell = ws.cell(r, j, float(v) if isinstance(v, Decimal) else v)
                cell.border = st["box"]
                if j in (3, 4, 5):
                    cell.number_format = "0.00%"
            if prob:
                fill = st["red"] if any(("负数" in p or "超过 100%" in p or "认不出" in p) for p in prob) \
                    else st["yellow"]
                for j in range(1, len(head) + 1):
                    ws.cell(r, j).fill = fill
            r += 1
    if not res["groups"]:
        ws.cell(2, 1, "没找到掉落表（要有「怪物、道具、掉率」三列）")
    for j, w in enumerate([16, 16, 10, 11, 11, 34], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("产出消耗")
    head2 = ["类型", "项目", "每日产出", "每日消耗", "差额", "判定"]
    ws2.append(head2)
    _head(ws2, 1, head2, st)
    pie = {}
    for x in res.get("prod_rows", []):
        pie.setdefault((x["kind"], x["item"]), [D(0), D(0)])[0] += (x["amount"] or D(0))
    for x in res.get("cons_rows", []):
        pie.setdefault((x["kind"], x["item"]), [D(0), D(0)])[1] += (x["amount"] or D(0))
    i = 2
    for (kind, item), (p, c) in sorted(pie.items(), key=lambda kv: (kv[0][0], kv[0][1])):
        diff = p - c
        judge = "平衡" if diff == 0 else ("堆积" if diff > 0 else "缺口")
        if kind == "道具":
            t = res["items"].get(item)
            if t:
                judge = t["judge"]
        for j, v in enumerate([kind, item, p, c, diff, judge], 1):
            cell = ws2.cell(i, j, float(v) if isinstance(v, Decimal) else v)
            cell.border = st["box"]
            if j in (3, 4, 5) and v is not None:
                cell.number_format = "#,##0.00"
        if judge in ("堆积", "缺口", "只产出不消耗", "只消耗无产出"):
            for j in range(1, len(head2) + 1):
                ws2.cell(i, j).fill = st["yellow"]
        i += 1
    if i == 2:
        ws2.cell(2, 1, "没找到产出 / 消耗表（要有「名称」「数量」两列）")
    for j, w in enumerate([8, 18, 13, 13, 12, 15], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    ws3 = wb.create_sheet("净流入")
    m = res["money"]
    ws3.append(["指标", "数值", "说明"])
    _head(ws3, 1, ["指标", "数值", "说明"], st)
    verdict = "没算"
    if m["rate"] is not None:
        if m["rate"] > meta["flow"]:
            verdict = "通胀（净流入过大）"
        elif m["rate"] < -meta["flow"]:
            verdict = "紧缩（净流出过大）"
        else:
            verdict = "平衡"
    items = [
        ("货币日产出", m["prod"], "产出表里类型=货币的每日数量合计"),
        ("货币日消耗", m["cons"], "消耗表里类型=货币的每日数量合计"),
        ("日净流入", m["net"], "产出 − 消耗；正数是通胀，负数是紧缩"),
        ("净流入率", m["rate"], "净流入 ÷ 日消耗"),
        ("判定", verdict, f"阈值 ±{pct(meta['flow'], 0)}，--flow-tol 可改"),
        ("建议日消耗", m["prod"] if m["rate"] is not None and m["rate"] > meta["flow"] else None,
         "要把净流入压到 0，消耗至少要提到这个数"),
    ]
    for i, (k, v, note) in enumerate(items, 2):
        ws3.cell(i, 1, k).border = st["box"]
        c = ws3.cell(i, 2, float(v) if isinstance(v, Decimal) else v)
        c.border = st["box"]
        if k == "净流入率" and v is not None:
            c.number_format = "0.00%"
        elif isinstance(v, (int, float, Decimal)):
            c.number_format = "#,##0.00"
        ws3.cell(i, 3, note).border = st["box"]
        ws3.cell(i, 3).alignment = st["wrap"]
        ws3.cell(i, 1).font = st["Font"](bold=(k == "判定"))
    if verdict.startswith("通胀"):
        for j in range(1, 4):
            ws3.cell(6, j).fill = st["yellow"]
    for j, w in enumerate([16, 16, 60], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w
    wb.save(str(out))
    return len(res["groups"]) + len(pie) + len(items)


def build_issues(out, res, sug, meta):
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter
    st = _styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "异常清单"
    head = ["级别", "位置", "问题", "怎么改"]
    ws.append(head)
    _head(ws, 1, head, st)
    for i, p in enumerate(res["problems"], 2):
        ws.append([p["lv"], p["where"], p["what"], p["fix"]])
        fill = st["red"] if p["lv"] == "✘" else (st["yellow"] if p["lv"] == "⚠" else None)
        for j in range(1, len(head) + 1):
            ws.cell(i, j).border = st["box"]
            ws.cell(i, j).alignment = st["wrap"]
            if fill:
                ws.cell(i, j).fill = fill
    for j, w in enumerate([6, 22, 56, 62], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("调整建议")
    head2 = ["方向", "问题", "建议"]
    ws2.append(head2)
    _head(ws2, 1, head2, st)
    for i, (d, q, s) in enumerate(sug, 2):
        for j, v in enumerate([d, q, s], 1):
            ws2.cell(i, j, v).border = st["box"]
            ws2.cell(i, j).alignment = st["wrap"]
    if not sug:
        ws2.cell(2, 1, "没有需要调的地方。")
    for j, w in enumerate([12, 56, 66], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    ws3 = wb.create_sheet("统计")
    ws3.append(["级别", "条数", "说明"])
    _head(ws3, 1, ["级别", "条数", "说明"], st)
    desc = {"✘": "必须改：算不出来或者明显错了", "⚠": "留意：数值能算，但平衡上有问题",
            "·": "看一眼：不影响合计"}
    for i, lv in enumerate(("✘", "⚠", "·"), 2):
        ws3.cell(i, 1, lv).border = st["box"]
        ws3.cell(i, 2, res["counts"][lv]).border = st["box"]
        ws3.cell(i, 3, desc[lv]).border = st["box"]
    ws3.cell(5, 1, "合计").font = st["Font"](bold=True)
    ws3.cell(5, 2, len(res["problems"])).font = st["Font"](bold=True)
    ws3.cell(5, 3, meta["note"]).font = st["Font"](bold=True)
    ws3.cell(5, 3).alignment = st["wrap"]
    for j, w in enumerate([8, 8, 70], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w
    wb.save(str(out))
    return len(res["problems"])


# ---------- 命令 ----------

def load_all(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    book, sheets = read_config(f, getattr(a, "sheet", None))
    lv_sheet = sheets["level"]
    levels = read_levels(lv_sheet["rows"], lv_sheet["hrow"], lv_sheet["cols"])
    if not levels:
        raise hk.UserError(f"「{lv_sheet['sheet']}」里只有表头，没有等级数据；先跑 sample 看看表该怎么填")
    if not any(r["level"] is not None for r in levels):
        raise hk.UserError("等级表里没有一行能认出等级：等级列填 1、2、8，别写「一」「Lv.」这类")
    drops, prod, cons = [], [], []
    if "drop" in sheets:
        s = sheets["drop"]
        drops = read_drops(s["rows"], s["hrow"], s["cols"])
    if "prod" in sheets:
        s = sheets["prod"]
        prod = read_flows(s["rows"], s["hrow"], s["cols"])
    if "cons" in sheets:
        s = sheets["cons"]
        cons = read_flows(s["rows"], s["hrow"], s["cols"])
    return f, sheets, levels, drops, prod, cons


def build_opt(a):
    try:
        jump = D(str(a.jump))
        cap = D(str(a.rate_cap))
        flow = D(str(a.flow_tol))
    except InvalidOperation:
        raise hk.UserError("--jump、--rate-cap、--flow-tol 要写小数，比如 0.3、0.5、0.2")
    if not (0 < jump < 10):
        raise hk.UserError(f"--jump 要在 0 到 10 之间（0.3 就是 30%）：{jump}")
    if not (0 < cap <= 1):
        raise hk.UserError(f"--rate-cap 要在 0 到 1 之间（0.5 就是 50%）：{cap}")
    if not (0 < flow < 10):
        raise hk.UserError(f"--flow-tol 要在 0 到 10 之间（0.2 就是 20%）：{flow}")
    return {"jump": jump, "cap": cap, "flow": flow}


def cmd_balance(a):
    opt = build_opt(a)
    f, sheets, levels, drops, prod, cons = load_all(a)
    res = analyze(levels, drops, prod, cons, opt)

    max_lv = max((r["level"] for r in res["levels"]), default=0)
    if a.target_level is None:
        target = max_lv
    else:
        try:
            target = int(a.target_level)
        except (TypeError, ValueError):
            raise hk.UserError(f"--target-level 要写整数：{a.target_level}")
    if target < 2:
        raise hk.UserError("--target-level 至少是 2")
    try:
        days = D(str(a.days))
        exp_day = D(str(a.exp_per_day))
    except InvalidOperation:
        raise hk.UserError("--days、--exp-per-day 要写数字")
    if days <= 0:
        raise hk.UserError("--days 要大于 0")
    if exp_day <= 0:
        raise hk.UserError("--exp-per-day 要大于 0")
    shape = parse_curve(a.curve)
    try:
        growth = D(str(a.growth))
    except InvalidOperation:
        raise hk.UserError("--growth 要写数字，比如 1.12")
    curve = build_curve(target, days, exp_day, shape, growth)
    sug = suggest(res, curve, opt)

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    x1 = hk.new_path(out_dir / "数值平衡表.xlsx")
    x2 = hk.new_path(out_dir / "掉落与经济.xlsx")
    x3 = hk.new_path(out_dir / "异常与建议.xlsx")
    meta = {
        "jump": opt["jump"], "cap": opt["cap"], "flow": opt["flow"],
        "note": (f"数据来源：{f.name}（工作表：{'、'.join(v['sheet'] for v in sheets.values())}）；"
                 f"曲线 {CURVE_CN[shape]}，目标 Lv{target}，期望 {num(days, 0)} 天，"
                 f"每日经验 {num(exp_day, 0)}。"),
    }
    res["prod_rows"] = prod
    res["cons_rows"] = cons
    build_balance(x1, res, curve, meta)
    build_econ(x2, res, meta)
    build_issues(x3, res, sug, meta)

    print(f"读表：{f.name}")
    for role, s in sheets.items():
        print(f"  · {ROLE_CN[role]}「{s['sheet']}」表头在第 {s['hrow'] + 1} 行，认出 "
              f"{len(s['cols'])} 列：" + "、".join(ROLE_COL_CN[role][k] for k in ORDER[role] if k in s["cols"]))
    if "drop" not in sheets:
        print("  · 没找到掉落表（要有「怪物、道具、掉率」三列），掉率这一块跳过")
    if "prod" not in sheets and "cons" not in sheets:
        print("  · 没找到产出 / 消耗表（要有「名称」「数量」两列），经济这一块跳过")

    print(f"\n一、等级与曲线（{CURVE_CN[shape]}，目标 Lv{target}，{num(days, 0)} 天，"
          f"每日 {num(exp_day, 0)} 经验）")
    print(f"  曲线系数 a = {float(curve['coef']):.4f}；"
          f"Lv1 要 {num(curve['rows'][0]['exp'], 0)}，Lv{target - 1} 要 "
          f"{num(curve['rows'][-1]['exp'], 0)}，累计 {num(curve['total'], 0)}")
    rows = [[r["level"], r["exp"], r["cum"] and r["cum"], r["days"]] for r in curve["rows"][:8]]
    print_table(["等级", "本级经验", "累计经验", "累计天数"],
                [[str(r[0]), num(r[1], 0), num(r[2], 0), num(r[3], 1)] for r in rows])
    if len(curve["rows"]) > 8:
        print(f"  （还有 {len(curve['rows']) - 8} 级，见「数值平衡表.xlsx · 等级曲线」）")
    print(f"  表里共 {res['n_levels']} 级（最高 Lv{max_lv}），"
          f"等级重复 {len(res['dups'])} 行")

    print("\n二、属性成长")
    jumps = [p for p in res["problems"] if "涨了" in p["what"]]
    print(f"  相邻等级属性涨幅超过 {pct(opt['jump'], 0)} 的：{len(jumps)} 处")
    for p in jumps[:4]:
        print(f"  ⚠ {p['where']}　{p['what']}")

    print("\n三、掉落")
    print(f"  掉落组 {len(res['groups'])} 个，明细 {res['n_drops']} 行")
    for name, g in list(res["groups"].items())[:6]:
        print(f"  {name}：合计 {pct(g['sum'])}" + ("" if abs(g["sum"] - 1) <= TOL_RATE else "　✘ 不等于 100%"))

    m = res["money"]
    print("\n四、经济")
    if m["prod"] == 0 and m["cons"] == 0:
        print("  没有货币项（产出 / 消耗表里类型写「货币」）")
    else:
        print(f"  货币：日产出 {num(m['prod'], 0)}，日消耗 {num(m['cons'], 0)}，"
              f"净流入 {num(m['net'], 0)}" + (f"（{pct(m['rate'])}）" if m["rate"] is not None else ""))
    for name, v in list(res["items"].items())[:6]:
        print(f"  {name}：产出 {num(v['p'], 0)} / 消耗 {num(v['c'], 0)} → {v['judge']}")

    print(f"\n五、检查：✘ {res['counts']['✘']} 条，⚠ {res['counts']['⚠']} 条，"
          f"· {res['counts']['·']} 条（共 {len(res['problems'])} 条）")
    for p in res["problems"][:6]:
        print(f"  {p['lv']} {p['where']}　{p['what']}")
    if len(res["problems"]) > 6:
        print(f"  （还有 {len(res['problems']) - 6} 条，见「异常与建议.xlsx · 异常清单」）")

    print(f"\n六、调整建议 {len(sug)} 条")
    for d, q, s in sug[:4]:
        print(f"  [{d}] {s}")

    print("\n已生成：")
    print(f"  {x1}")
    print("    等级曲线（表内 vs 反推、累计经验、累计天数）+ 属性成长（环比、跳跃标黄）")
    print(f"  {x2}")
    print("    掉率（组内合计、单次上限）+ 产出消耗（差额、判定）+ 净流入（通胀/紧缩）")
    print(f"  {x3}")
    print("    异常清单（✘ 必须改、⚠ 留意、· 看一眼）+ 调整建议 + 统计")
    print("\n改完配置重新跑，同名文件不覆盖，会自动加 _2。")
    return 0


ROLE_COL_CN = {
    "level": {"level": "等级", "exp": "升级经验", "hp": "生命", "atk": "攻击", "def": "防御"},
    "drop": {"monster": "怪物", "item": "道具", "rate": "掉率"},
    "prod": {"kind": "类型", "item": "名称", "amount": "每日产出"},
    "cons": {"kind": "类型", "item": "名称", "amount": "每日消耗"},
}


def cmd_check(a):
    if not getattr(a, "file", None):
        return self_test()
    opt = build_opt(a)
    f, sheets, levels, drops, prod, cons = load_all(a)
    res = analyze(levels, drops, prod, cons, opt)
    print(f"检查 {f.name}：等级 {len(levels)} 行、掉落 {len(drops)} 行、"
          f"产出 {len(prod)} 行、消耗 {len(cons)} 行")
    for role, s in sheets.items():
        print(f"  · {ROLE_CN[role]}「{s['sheet']}」表头在第 {s['hrow'] + 1} 行")
    print(f"  阈值：属性跳跃 {pct(opt['jump'], 0)}、单次掉率 {pct(opt['cap'], 0)}、"
          f"货币净流入 ±{pct(opt['flow'], 0)}")
    print()
    if not res["problems"]:
        print("没发现问题。")
        return 0
    for p in res["problems"]:
        print(f"{p['lv']} {p['where']}　{p['what']}")
        print(f"   → {p['fix']}")
    c = res["counts"]
    print(f"\n共 {len(res['problems'])} 条：✘ {c['✘']} 条必须改，⚠ {c['⚠']} 条留意，"
          f"· {c['·']} 条看一眼。改完再跑 balance 出正式的三份表。")
    return 0


def self_test():
    print("内置例子自检（游戏数值平衡表）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    opt = {"jump": D("0.30"), "cap": D("0.5"), "flow": D("0.2")}

    def L(row, lv, exp, hp, atk, df):
        return {"row": row, "level": lv, "raw_level": str(lv), "exp": None if exp is None else D(str(exp)),
                "raw_exp": exp, "hp": None if hp is None else D(str(hp)),
                "atk": None if atk is None else D(str(atk)),
                "def": None if df is None else D(str(df))}

    def DR(row, mon, item, rate):
        v, note = parse_rate(rate)
        return {"row": row, "monster": mon, "item": item, "rate": v, "raw_rate": rate, "note": note}

    def FL(row, kind, item, amt):
        return {"row": row, "kind": kind, "item": item, "amount": None if amt is None else D(str(amt)),
                "raw_amount": amt, "note": ""}

    print("\n例子 1：经验单调、属性平稳，全绿")
    lv = [L(2, 1, 100, 1000, 100, 50), L(3, 2, 200, 1100, 110, 55),
          L(4, 3, 400, 1210, 121, 60)]
    dr = [DR(2, "史莱姆", "金币", "0.4"), DR(3, "史莱姆", "药水", 0.35), DR(4, "史莱姆", "材料", 0.25)]
    fl_p = [FL(2, "货币", "金币", 1000), FL(3, "道具", "药水", 10)]
    fl_c = [FL(2, "货币", "金币", 1000), FL(3, "道具", "药水", 10)]
    r = analyze(lv, dr, fl_p, fl_c, opt)
    ok(r["counts"]["✘"] == 0, f"没有 ✘（实际 {r['counts']['✘']}）")
    ok(r["counts"]["⚠"] == 0, f"没有 ⚠（实际 {r['counts']['⚠']}）")
    ok(r["groups"]["史莱姆"]["sum"] == D("1.0"), "掉率合计 = 0.4 + 0.35 + 0.25 = 100%")

    print("\n例子 2：经验倒挂 + 等级重复 + 等级缺失")
    lv2 = [L(2, 1, 100, 1000, 100, 50), L(3, 2, 500, 1100, 110, 55),
           L(4, 3, 300, 1210, 121, 60), L(5, 3, 700, 1210, 121, 60),
           L(6, 5, 900, 1400, 140, 68)]
    r2 = analyze(lv2, [], [], [], opt)
    ok(any("经验不单调" in p["what"] for p in r2["problems"]), "Lv2 → Lv3 经验 500 → 300，报经验不单调")
    ok(any("重复" in p["what"] and p["lv"] == "✘" for p in r2["problems"]), "Lv3 出现两次，报重复等级")
    ok(any("等级缺失" in p["what"] and "4" in p["where"] for p in r2["problems"]), "缺 Lv4，报等级缺失")
    ok(r2["n_levels"] == 4, f"去重后 4 级（实际 {r2['n_levels']}）")

    print("\n例子 3：属性跳跃（默认超 30% 标异常）")
    lv3 = [L(2, 1, 100, 1000, 100, 50), L(3, 2, 200, 1301, 110, 55)]
    r3 = analyze(lv3, [], [], [], opt)
    ok(any("涨了" in p["what"] and "生命" in p["what"] for p in r3["problems"]),
       "生命 1000 → 1301（+30.1%），报跳跃")
    lv3b = [L(2, 1, 100, 1000, 100, 50), L(3, 2, 200, 1300, 110, 55)]
    r3b = analyze(lv3b, [], [], [], opt)
    ok(not any("涨了" in p["what"] for p in r3b["problems"]), "生命 +30.0% 正好不超阈值，不报")

    print("\n例子 4：掉率合计、单次上限、负掉率")
    r4 = analyze([], [DR(2, "哥布林", "金币", 0.6), DR(3, "哥布林", "药水", 0.3)], [], [], opt)
    ok(any("不到 100%" in p["what"] for p in r4["problems"]), "0.6 + 0.3 = 90%，报合计不足")
    ok(any("超过上限" in p["what"] for p in r4["problems"]), "单次 60% 超过 50%，报超上限")
    r4b = analyze([], [DR(2, "邪龙", "金币", -0.1), DR(3, "邪龙", "装备", 0.7),
                       DR(4, "邪龙", "材料", 0.4)], [], [], opt)
    ok(any("负数" in p["what"] for p in r4b["problems"]), "掉率 -10%，报负数")
    ok(abs(r4b["groups"]["邪龙"]["sum"] - D("1.0")) <= TOL_RATE,
       "含负数时组合计正好 1.00（-0.1+0.7+0.4），合计不报错，只报负数")
    r4c = analyze([], [DR(2, "A", "金币", 0.55), DR(3, "A", "药水", 0.50)], [], [], opt)
    ok(any("超过 100%" in p["what"] for p in r4c["problems"]), "0.55 + 0.50 = 105%，报合计超 100%")
    ok(parse_rate("35%")[0] == D("0.35"), "「35%」读成 0.35")
    ok(parse_rate(35)[0] == D("0.35"), "数字 35 读成 0.35（大于 1 按百分数）")

    print("\n例子 5：货币净流入过大、道具缺口")
    r5 = analyze([], [], [FL(2, "货币", "金币", 1300), FL(3, "道具", "强化石", 120)],
                 [FL(2, "货币", "金币", 1000), FL(3, "道具", "强化石", 150)], opt)
    ok(r5["money"]["net"] == D("300"), f"净流入 1300 − 1000 = {r5['money']['net']}（应 300）")
    ok(abs(r5["money"]["rate"] - D("0.3")) < D("0.0001"), f"净流入率 = 300 ÷ 1000 = {pct(r5['money']['rate'])}（应 30%）")
    ok(any("净流入过大" in p["what"] for p in r5["problems"]), "净流入 30% 超过 20%，报净流入过大")
    ok(r5["items"]["强化石"]["judge"] == "缺口", "强化石 产 120 / 耗 150 → 缺口")
    r5b = analyze([], [], [FL(2, "货币", "金币", 1200)], [FL(2, "货币", "金币", 1000)], opt)
    ok(not any("净流入过大" in p["what"] for p in r5b["problems"]), "净流入 20% 正好到阈值，不报")
    r5c = analyze([], [], [FL(2, "货币", "金币", 750)], [FL(2, "货币", "金币", 1000)], opt)
    ok(any("净流出过大" in p["what"] for p in r5c["problems"]), "净流出 750 ÷ 1000 = -25%，报紧缩")
    ok(r5c["items"] == {}, "货币不混进道具明细")

    print("\n例子 6：经验曲线反推（一次 / 二次 / 指数）")
    c1 = build_curve(5, D("10"), D("100"), "linear", D("1.12"))
    exps = [float(x["exp"]) for x in c1["rows"]]
    ok(exps == [100.0, 200.0, 300.0, 400.0], f"一次：权重 1:2:3:4，目标 5 级 10 天 100/天 → {exps}")
    ok(abs(float(c1["rows"][-1]["cum"]) - 1000) < 1e-6, "累计经验 = 10 天 × 100 = 1000")
    ok(abs(float(c1["rows"][-1]["days"]) - 10) < 1e-9, "到达目标等级正好 10 天")
    c2 = build_curve(5, D("10"), D("100"), "quad", D("1.12"))
    e2 = [float(x["exp"]) for x in c2["rows"]]
    ok(abs(sum(e2) - 1000) < 1e-6 and abs(e2[1] / e2[0] - 4) < 1e-9,
       f"二次：权重 1:4:9:16，二级经验是一级的 4 倍（{e2[0]:.2f} → {e2[1]:.2f}）")
    c3 = build_curve(5, D("10"), D("100"), "exp", D("1.12"))
    e3 = [float(x["exp"]) for x in c3["rows"]]
    ok(abs(e3[1] / e3[0] - 1.12) < 1e-9, f"指数：公比 1.12（{e3[0]:.2f} → {e3[1]:.2f}）")
    ok(abs(sum(e3) - 1000) < 1e-6, "指数曲线也正好缩放到 1000")
    ok(parse_curve("一次") == "linear" and parse_curve("quad") == "quad"
       and parse_curve("指数") == "exp", "一次/二次/指数 三种写法都认")

    print("\n例子 7：建议里给出可落地的数")
    r7 = analyze([L(2, 1, 100, 1000, 100, 50), L(3, 2, 200, 1100, 110, 55)],
                 [DR(2, "哥布林", "金币", 0.55), DR(3, "哥布林", "药水", 0.30)], [], [], opt)
    sug = suggest(r7, c1, opt)
    msg = [s for _, q, s in sug if "改成" in s]
    ok(any("0.70%" in s or "70.0%" in s or "0.7000%" in s or "55.00%" in s for s in msg),
       "掉率建议里带上改后的具体数值")
    ok(any("超" in q or "上限" in q or "合计" in q for _, q, _ in sug), "合计不足也进了建议")

    print(f"\n自检结果：{'全部通过' if not fails else str(len(fails)) + ' 条不通过'}")
    return 0 if not fails else 2


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    out = Path(a.out).expanduser() if a.out else Path.cwd() / "数值配置.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "数值配置.xlsx"
    out = hk.new_path(out)

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")

    def sheet(wb, title, head, rows, widths, first=False):
        ws = wb.active if first else wb.create_sheet(title)
        ws.title = title
        ws.append(head)
        for j, h in enumerate(head, 1):
            c = ws.cell(1, j)
            c.font = Font(bold=True)
            c.fill = head_fill
            c.alignment = center
            c.border = box
        for i, row in enumerate(rows, 2):
            for j, v in enumerate(row, 1):
                ws.cell(i, j, v).border = box
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w
        ws.freeze_panes = "A2"

    wb = Workbook()
    lv = [
        (1, 100, 1000, 100, 50), (2, 200, 1120, 109, 54), (3, 340, 1250, 119, 58),
        (4, 520, 1400, 130, 63), (5, 780, 1560, 141, 68), (6, 1150, 1740, 154, 73),
        (7, 1650, 1940, 168, 79), (9, 2400, 2380, 199, 92), (10, 1900, 2600, 217, 98),
        (11, 3500, 2840, 237, 105), (12, 4800, 3100, 258, 112), (12, 5000, 3100, 258, 112),
        (13, 6400, 3390, 282, 120), (14, 8300, 3700, 308, 128), (15, 10500, 4040, 336, 137),
        (16, 13000, 4400, 440, 150),
    ]
    sheet(wb, "等级", ["等级", "升到下一级所需经验", "生命上限", "攻击上限", "防御上限"],
          lv, [8, 18, 12, 12, 12], first=True)

    drops = [
        ("史莱姆", "金币袋", 0.45), ("史莱姆", "强化石", 0.35), ("史莱姆", "体力药水", 0.15),
        ("哥布林", "金币袋", 0.55), ("哥布林", "强化石", 0.30), ("哥布林", "体力药水", 0.15),
        ("石巨人", "强化石", 0.60), ("石巨人", "复活币", 0.35), ("石巨人", "稀有装备", 0.10),
        ("暗影法师", "金币袋", 0.40), ("暗影法师", "强化石", 0.35), ("暗影法师", "复活币", 0.30),
        ("邪龙", "金币袋", -0.10), ("邪龙", "稀有装备", 0.70), ("邪龙", "强化石", 0.40),
    ]
    sheet(wb, "掉落", ["怪物", "道具", "掉率"], drops, [14, 14, 10])

    prod = [("货币", "金币", 8000), ("道具", "强化石", 120), ("道具", "体力药水", 30)]
    sheet(wb, "产出", ["类型", "名称", "每日产出"], prod, [10, 14, 12])
    cons = [("货币", "金币", 6000), ("道具", "强化石", 150), ("道具", "体力药水", 20),
            ("道具", "复活币", 10)]
    sheet(wb, "消耗", ["类型", "名称", "每日消耗"], cons, [10, 14, 12])

    ws = wb.create_sheet("说明")
    ws["A1"] = "这份示例故意留了这些情况"
    ws["A1"].font = Font(bold=True, size=12)
    lines = [
        "等级 16 行：Lv8 缺失、Lv12 重复两次、Lv10 经验比 Lv9 小（倒挂）。",
        "Lv16 攻击从 336 跳到 440（+31.0%），超过 30% 的跳跃阈值。",
        "史莱姆组掉率 0.45+0.35+0.15 = 95%，不到 100%。",
        "石巨人组 0.60+0.35+0.10 = 105%，超过 100%。",
        "哥布林组金币袋 55%、石巨人强化石 60%、邪龙稀有装备 70%，都超过 50% 的单次上限。",
        "邪龙金币袋 -10%，是负掉率。",
        "货币日产出 8000、日消耗 6000，净流入 2000（+33.3%），超过 20% 算通胀。",
        "强化石产 120 / 耗 150 是缺口，体力药水 30 / 20 是堆积，复活币只消耗不产出。",
        "跑 balance 数值配置.xlsx 看异常清单；加 --curve 一次/二次/指数 换曲线。",
    ]
    for i, t in enumerate(lines, 3):
        ws.cell(i, 1, t)
    ws.column_dimensions["A"].width = 88

    wb.save(str(out))
    print(f"已存：{out}（等级 16 行 + 掉落 15 行 + 产出 3 行 + 消耗 4 行 + 说明）")
    print("故意留的：经验倒挂 1 处、等级重复 1 处、缺级 1 个、属性跳跃 1 处、"
          "掉率合计不对 2 组、单次超 50% 3 条、负掉率 1 条、货币净流入 +33.3%。")
    print("\n接着跑：balance 数值配置.xlsx")
    print("　　　　balance 数值配置.xlsx --curve 二次 --target-level 20 --days 45")
    print("　　　　check（内置例子自检）")
    return 0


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
    p = argparse.ArgumentParser(prog="sz.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("balance", help="读数值配置，出数值平衡表、掉落与经济、异常与建议三份 Excel")
    c.add_argument("file", help="数值配置.xlsx（等级、掉落、产出、消耗四张表）")
    c.add_argument("--sheet", help="只读某一张表（一般不用）")
    c.add_argument("--curve", default="linear",
                   help="曲线：一次（等差，默认）/ 二次（平方）/ 指数（等比）")
    c.add_argument("--target-level", type=int, help="目标等级，默认取表里最高等级")
    c.add_argument("--days", default=str(DEFAULT_DAYS), help="到目标等级期望几天，默认 30")
    c.add_argument("--exp-per-day", default=str(DEFAULT_EXP_DAY),
                   help="每日经验产出，默认 5000（掉落里能算出来就填你的真实值）")
    c.add_argument("--growth", default=str(DEFAULT_GROWTH), help="指数曲线的公比，默认 1.12")
    c.add_argument("--jump", default=str(DEFAULT_JUMP), help="属性跳跃阈值，默认 0.30")
    c.add_argument("--rate-cap", default=str(DEFAULT_CAP), help="单次掉率上限，默认 0.5")
    c.add_argument("--flow-tol", default=str(DEFAULT_FLOW), help="货币净流入阈值，默认 0.2")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="不带文件=内置自检；带文件=检查这张配置表")
    c.add_argument("file", nargs="?", help="数值配置.xlsx（不填就自检）")
    c.add_argument("--sheet", help="只读某一张表")
    c.add_argument("--jump", default=str(DEFAULT_JUMP), help="属性跳跃阈值，默认 0.30")
    c.add_argument("--rate-cap", default=str(DEFAULT_CAP), help="单次掉率上限，默认 0.5")
    c.add_argument("--flow-tol", default=str(DEFAULT_FLOW), help="货币净流入阈值，默认 0.2")

    c = s.add_parser("sample", help="造示例：等级 16 行、掉落 15 行、产出消耗带问题")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    return hk.run(p, {"balance": cmd_balance, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
