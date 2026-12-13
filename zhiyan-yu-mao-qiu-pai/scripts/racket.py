"""羽毛球拍选型对比：读选拍需求（水平、打法、预算、力量、是否双打）和候选球拍
（品牌、型号、重量、平衡点、中杆硬度、推荐磅数、价格、材质），按水平和打法匹配重量、
平衡点、中杆硬度，判磅数上限，算参数匹配分，再结合价格排名（25%）和材质（15%）算性价比分，
排序给推荐前 3；查参数缺失、价格为负或 0、磅数越界、型号重复、重量写法认不出、平衡点不认识。
本机出对比表、推荐清单、汇总三份 Excel。不联网、不调模型、不上传数据。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
import unicodedata
from decimal import Decimal, InvalidOperation
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("选拍对比只按表里的参数算：水平、打法、预算、力量以你填的为准；"
            "重量、平衡点、中杆硬度是厂家标称值，手感和实际打感还要自己试打。")

# ---------- 表头 ----------

NEED_ALIASES = {
    "level": ("水平", "水平等级", "技术等级", "球龄水平", "程度", "等级"),
    "style": ("打法", "打法类型", "球风", "风格", "偏好", "类型"),
    "budget": ("预算元", "预算", "预算金额", "价格预算", "预算价格", "最高预算"),
    "power": ("力量", "力量水平", "自身力量", "发力", "体能", "力量大小"),
    "doubles": ("是否双打", "双打", "是否双打为主", "单打双打", "双打为主", "打法场景"),
}
NEED_ORDER = ["level", "style", "budget", "power", "doubles"]
NEED_NAME = {"level": "水平", "style": "打法", "budget": "预算元",
             "power": "力量", "doubles": "是否双打"}

CAND_ALIASES = {
    "brand": ("品牌", "厂商", "牌子", "厂牌"),
    "model": ("型号", "款式", "品名", "球拍型号", "产品型号", "系列型号"),
    "weight": ("重量", "拍重", "重量规格", "拍身重量", "规格", "重量档"),
    "balance": ("平衡点", "平衡", "头重头轻", "拍头平衡", "平衡位置"),
    "shaft": ("中杆硬度", "中杆", "杆硬度", "硬度", "中杆软硬", "拍杆硬度"),
    "tension": ("推荐磅数", "磅数", "推荐拉线磅数", "拉线磅数", "建议磅数", "适合磅数"),
    "price": ("价格", "价格元", "售价", "单价", "参考价", "报价"),
    "material": ("材质", "材料", "拍框材质", "材质说明", "碳素等级"),
}
CAND_ORDER = ["brand", "model", "weight", "balance", "shaft", "tension", "price", "material"]
CAND_NAME = {"brand": "品牌", "model": "型号", "weight": "重量", "balance": "平衡点",
             "shaft": "中杆硬度", "tension": "推荐磅数", "price": "价格", "material": "材质"}

WEIGHT_ORDER = ["2U", "3U", "4U", "5U", "6U"]
BALANCE_ORDER = ["头重", "均衡", "头轻"]

LEVELS = ("新手", "进阶", "高手")
STYLES = ("进攻", "防守", "均衡")

# 重量、平衡点、中杆的匹配口径
LEVEL_WEIGHTS = {"新手": {"4U", "5U"}, "进阶": {"3U", "4U", "5U"}, "高手": {"3U", "4U"}}
STYLE_WEIGHTS = {"进攻": {"3U", "4U"}, "防守": {"4U", "5U"}, "均衡": {"4U", "5U"}}
STYLE_BALANCE = {"进攻": "头重", "防守": "头轻", "均衡": "均衡"}
SHAFT_SCORE = {
    "新手": {"软": 100.0, "中": 85.0, "硬": 30.0},
    "进阶": {"中": 100.0, "软": 75.0, "硬": 85.0},
    "高手": {"硬": 100.0, "中": 85.0, "软": 40.0},
}
TENSION_LIMIT = {"新手": 24, "进阶": 27, "高手": 30}


# ---------- 通用 ----------

def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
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


def find_header(rows, aliases, order, must=()):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, aliases, order)
        sc = len(cols) + (3 * sum(1 for m in must if m in cols))
        if sc > best[0]:
            best = (sc, i, cols)
    if best[1] is None or best[0] < 2 or any(m not in best[2] for m in must):
        return None, {}
    return best[1], best[2]


def read_sheets(f, sheet=None):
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


def cell(row, i):
    return row[i] if i is not None and i < len(row) else None


def blank(v):
    return v is None or (isinstance(v, str) and not v.strip())


# ---------- 解析 ----------

def parse_level(v):
    s = norm(v)
    if not s:
        return None
    if any(k in s for k in ("新手", "初学", "入门", "初级", "beginner", "菜鸟")):
        return "新手"
    if any(k in s for k in ("高手", "高级", "专业", "资深", "advanced", "精英")):
        return "高手"
    if any(k in s for k in ("进阶", "中级", "提高", "业余")):
        return "进阶"
    return None


def parse_style(v):
    s = norm(v)
    if not s:
        return None
    if any(k in s for k in ("进攻", "攻击", "杀球", "暴力")):
        return "进攻"
    if any(k in s for k in ("防守", "反击", "拉吊")):
        return "防守"
    if any(k in s for k in ("均衡", "平衡", "全能", "控球")):
        return "均衡"
    return None


def parse_power(v):
    s = norm(v)
    if not s:
        return None
    if any(k in s for k in ("大", "强")):
        return "大"
    if any(k in s for k in ("小", "弱")):
        return "小"
    if any(k in s for k in ("中", "一般", "普通")):
        return "中"
    return None


def parse_yes(v):
    s = norm(v)
    if not s:
        return None
    if s in ("是", "双打", "有", "yes", "y", "1", "√", "true", "双打为主"):
        return True
    if s in ("否", "单打", "无", "no", "n", "0", "×", "false"):
        return False
    if "双打" in s:
        return True
    if "单打" in s:
        return False
    return None


def parse_money(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        try:
            return Decimal(str(v))
        except InvalidOperation:
            return None
    s = str(v).strip().replace(",", "").replace("，", "")
    s = re.sub(r"[￥¥元\s]", "", s)
    if not re.fullmatch(r"[+-]?\d+(?:\.\d+)?", s):
        return None
    try:
        return Decimal(s)
    except InvalidOperation:
        return None


def grams_to_u(g):
    if 90 <= g <= 110:
        return "2U"
    if 85 <= g < 90:
        return "3U"
    if 80 <= g < 85:
        return "4U"
    if 75 <= g < 80:
        return "5U"
    if 70 <= g < 75:
        return "6U"
    return None


def parse_weight(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return grams_to_u(float(v))
    s = str(v).strip()
    m = re.search(r"(?<![0-9])([2-6])\s*[uU](?![a-zA-Z])", s)
    if m:
        return f"{m.group(1)}U"
    mg = re.search(r"(\d{2,3}(?:\.\d+)?)\s*(?:[-~—–至到]\s*(\d{2,3}(?:\.\d+)?))?\s*(?:g|G|克)", s)
    if mg:
        a = float(mg.group(1))
        b = float(mg.group(2)) if mg.group(2) else a
        return grams_to_u((a + b) / 2)
    return None


def parse_balance(v):
    s = norm(v)
    if not s:
        return None
    if "头重" in s or "重头" in s:
        return "头重"
    if "头轻" in s or "轻头" in s:
        return "头轻"
    if "均衡" in s or "平衡" in s or s in ("适中", "中等", "中"):
        return "均衡"
    return None


def parse_shaft(v):
    s = norm(v)
    if not s:
        return None
    if "硬" in s:
        return "硬"
    if "软" in s:
        return "软"
    if "中" in s or "适" in s:
        return "中"
    return None


def parse_tension(v):
    """推荐磅数：24、24-26、24~26、24–26 都认，返回 (下限, 上限)。"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        x = float(v)
        return (x, x) if x > 0 else None
    s = str(v).strip().replace("磅", "")
    nums = [float(x) for x in re.findall(r"\d{1,2}(?:\.\d+)?", s)]
    if not nums:
        return None
    if len(nums) >= 2:
        lo, hi = min(nums[0], nums[1]), max(nums[0], nums[1])
    else:
        lo = hi = nums[0]
    return (lo, hi)


def fmt_tension(t):
    if not t:
        return ""
    lo, hi = t
    if abs(lo - hi) < 1e-9:
        return f"{lo:g}"
    return f"{lo:g}–{hi:g}"


def material_score(v):
    t = norm(v)
    if not t:
        return 60.0
    if any(k in t for k in ("高模量", "超高模量", "纳米碳管", "石墨烯",
                            "t1100", "t1000", "t800", "40t", "46t", "50t", "m40", "m46")):
        return 100.0
    if any(k in t for k in ("钢", "木", "铁")):
        return 35.0
    if any(k in t for k in ("碳纤维", "碳素", "全碳", "东丽", "碳")):
        return 85.0
    if any(k in t for k in ("钛", "玻纤", "玻璃纤维", "铝")):
        return 55.0
    return 60.0


# ---------- 读需求 ----------

def load_need(f, sheet=None):
    sheets = read_sheets(f, sheet)
    chosen = None
    for name, rows in sheets:
        hrow, cols = find_header(rows, NEED_ALIASES, NEED_ORDER, must=("level", "budget"))
        if hrow is not None:
            chosen = (name, rows, hrow, cols)
            break
    if chosen is None:
        raise hk.UserError("没找到选拍需求表：表头里要有「水平」「预算」，表头放在前几行，别合并单元格")
    name, rows, hrow, cols = chosen
    missing = [NEED_NAME[r] for r in NEED_ORDER if r not in cols]
    if missing:
        raise hk.UserError(f"「{name}」缺这些列：{'、'.join(missing)}；表头放在前几行，别合并单元格")
    vals = None
    for r in rows[hrow + 1:]:
        if any(not blank(c) for c in r):
            vals = r
            break
    if vals is None:
        raise hk.UserError(f"「{name}」只有表头，没有需求；先跑 sample 看看表该怎么填")

    issues, need = [], {}
    need["level"] = parse_level(cell(vals, cols["level"]))
    need["style"] = parse_style(cell(vals, cols["style"]))
    need["budget"] = parse_money(cell(vals, cols["budget"]))
    need["power"] = parse_power(cell(vals, cols["power"]))
    need["doubles"] = parse_yes(cell(vals, cols["doubles"]))
    raw = cell(vals, cols["level"])
    if need["level"] is None:
        issues.append(f"「水平」认不出（{raw}），写 新手 / 进阶 / 高手")
    raw = cell(vals, cols["style"])
    if need["style"] is None:
        issues.append(f"「打法」认不出（{raw}），写 进攻 / 防守 / 均衡")
    if need["budget"] is None or need["budget"] <= 0:
        issues.append("「预算元」要写正数，比如 800")
    raw = cell(vals, cols["power"])
    if need["power"] is None:
        issues.append(f"「力量」认不出（{raw}），写 小 / 中 / 大")
    raw = cell(vals, cols["doubles"])
    if need["doubles"] is None:
        issues.append(f"「是否双打」认不出（{raw}），写 是 / 否")
    if issues:
        raise hk.UserError("需求表要改：" + "；".join(issues))
    need["sheet"] = name
    need["file"] = f.name
    return need


# ---------- 读候选 ----------

def iter_rows_after(rows, hrow):
    for idx in range(hrow + 1, len(rows)):
        r = rows[idx]
        if any(not blank(c) for c in r):
            yield idx + 1, r


def parse_cand_row(row, cols, rowno):
    out = {"row": rowno}
    issues = []
    for role in CAND_ORDER:
        v = cell(row, cols[role])
        if blank(v):
            issues.append((rowno, "✘", f"「{CAND_NAME[role]}」空着", "这一列必须填，缺了没法算匹配"))
            out[role] = None
        else:
            out[role] = v
    if out["weight"] is not None:
        w = parse_weight(out["weight"])
        if w is None:
            issues.append((rowno, "✘", f"重量写法认不出（{out['weight']}）",
                           "写 3U / 4U / 5U，或 85g、85-89g"))
        out["weight_u"] = w
    if out["balance"] is not None:
        b = parse_balance(out["balance"])
        if b is None:
            issues.append((rowno, "✘", f"平衡点不认识（{out['balance']}）",
                           "写 头重 / 头轻 / 均衡"))
        out["balance_p"] = b
    if out["shaft"] is not None:
        s = parse_shaft(out["shaft"])
        if s is None:
            issues.append((rowno, "✘", f"中杆硬度不认识（{out['shaft']}）",
                           "写 软 / 中 / 硬"))
        out["shaft_p"] = s
    if out["tension"] is not None:
        t = parse_tension(out["tension"])
        if t is None:
            issues.append((rowno, "✘", f"推荐磅数认不出（{out['tension']}）",
                           "写 24 或 24-26"))
        elif t[0] < 18 or t[1] > 32:
            issues.append((rowno, "✘", f"磅数越界（{fmt_tension(t)}）",
                           "合理范围 18–32 磅，超出请核对"))
        out["tension_p"] = t
    if out["price"] is not None:
        p = parse_money(out["price"])
        if p is None:
            issues.append((rowno, "✘", f"价格认不出（{out['price']}）", "写数字，比如 699"))
        elif p <= 0:
            issues.append((rowno, "✘", f"价格不是正数（{out['price']}）", "价格要大于 0"))
        out["price_d"] = p
    if out["material"] is not None:
        out["mat_score"] = material_score(out["material"])
    out["issues"] = issues
    return out


def load_cands(f, sheet=None):
    sheets = read_sheets(f, sheet)
    chosen = None
    for name, rows in sheets:
        hrow, cols = find_header(rows, CAND_ALIASES, CAND_ORDER, must=("model", "price"))
        if hrow is not None:
            chosen = (name, rows, hrow, cols)
            break
    if chosen is None:
        raise hk.UserError("没找到候选球拍表：表头里要有「型号」「价格」，表头放在前几行，别合并单元格")
    name, rows, hrow, cols = chosen
    missing = [CAND_NAME[r] for r in CAND_ORDER if r not in cols]
    if missing:
        raise hk.UserError(f"「{name}」缺这些列：{'、'.join(missing)}；表头放在前几行，别合并单元格")
    cands = []
    for rowno, r in iter_rows_after(rows, hrow):
        cands.append(parse_cand_row(r, cols, rowno))
    if not cands:
        raise hk.UserError(f"「{name}」只有表头，没有球拍；先跑 sample 看看表该怎么填")

    seen = {}
    for c in cands:
        if blank(c["model"]):
            continue
        key = norm(c["model"])
        if key in seen:
            for x in (seen[key], c):
                x["issues"].append((x["row"], "✘", f"型号重复（{c['model']}）",
                                    "同一个型号只能出现一次，换成不同型号或删掉重复行"))
        else:
            seen[key] = c
    return name, cands


def hard_issues(items):
    return [i for c in items for i in c["issues"] if i[1] == "✘"]


def raise_if_bad(name, items):
    bad = hard_issues(items)
    if not bad:
        return
    lines = [f"第 {r} 行：{w}（{fx}）" if r else f"{w}（{fx}）" for r, _, w, fx in bad[:6]]
    more = f"；还有 {len(bad) - 6} 处" if len(bad) > 6 else ""
    raise hk.UserError(f"「{name}」有 {len(bad)} 处要改：" + "；".join(lines) + more)


# ---------- 匹配与打分 ----------

def allowed_weights(level, style, doubles):
    s = LEVEL_WEIGHTS[level] & STYLE_WEIGHTS[style]
    if doubles:
        s &= {"4U"}
    return s or STYLE_WEIGHTS[style]


def balance_target(style, doubles):
    return "均衡" if doubles else STYLE_BALANCE[style]


def tense_limit(level, power):
    return TENSION_LIMIT[level] - (2 if power == "小" else 0)


def weight_score(band, allowed):
    if band in allowed:
        return 100.0
    d = min(abs(WEIGHT_ORDER.index(band) - WEIGHT_ORDER.index(a))
            for a in allowed if a in WEIGHT_ORDER)
    return {1: 55.0, 2: 20.0}.get(d, 0.0)


def balance_score(b, target):
    d = abs(BALANCE_ORDER.index(b) - BALANCE_ORDER.index(target))
    return {0: 100.0, 1: 60.0}.get(d, 20.0)


def tension_score(lo, hi, limit):
    if hi <= limit:
        return 100.0
    if lo <= limit:
        return 60.0
    return 0.0


def evaluate(cands, need, use_style=None):
    style = use_style or need["style"]
    allowed = allowed_weights(need["level"], style, need["doubles"])
    target = balance_target(style, need["doubles"])
    limit = tense_limit(need["level"], need["power"])
    prices = sorted({c["price_d"] for c in cands})
    out = []
    for c in cands:
        w = weight_score(c["weight_u"], allowed)
        b = balance_score(c["balance_p"], target)
        s = SHAFT_SCORE[need["level"]].get(c["shaft_p"], 50.0)
        t = tension_score(c["tension_p"][0], c["tension_p"][1], limit)
        match = 0.40 * w + 0.25 * b + 0.20 * s + 0.15 * t
        rank = 1 + sum(1 for p in prices if p < c["price_d"])
        price_score = (100.0 * (len(prices) - rank) / (len(prices) - 1)) if len(prices) > 1 else 100.0
        mat = c.get("mat_score", 60.0)
        value = 0.60 * match + 0.25 * price_score + 0.15 * mat
        over = c["price_d"] > need["budget"]
        out.append(dict(c, allowed=allowed, target=target, limit=limit,
                        w=w, b=b, s=s, t=t, match=match, price_rank=rank,
                        price_score=price_score, mat=mat, value=value, over=over,
                        over_by=(c["price_d"] - need["budget"]) if over else Decimal("0"),
                        style=style))
    out.sort(key=lambda x: (-x["value"], -x["match"], x["price_d"]))
    for i, e in enumerate(out, 1):
        e["rank"] = i
    return out


def make_reason(e, need):
    parts = []
    if e["w"] >= 100:
        parts.append(f"重量 {e['weight_u']} 在推荐档位内")
    elif e["w"] >= 55:
        parts.append(f"重量 {e['weight_u']} 只差一档（推荐 {'/'.join(sorted(e['allowed']))}）")
    else:
        parts.append(f"重量 {e['weight_u']} 偏离推荐 {'/'.join(sorted(e['allowed']))}")
    if e["b"] >= 100:
        parts.append(f"平衡点{e['balance_p']}贴合{e['style']}")
    elif e["b"] >= 60:
        parts.append(f"平衡点{e['balance_p']}略偏（目标{e['target']}）")
    else:
        parts.append(f"平衡点{e['balance_p']}和{e['style']}不对路")
    if e["s"] >= 100:
        parts.append(f"中杆{e['shaft_p']}正合适")
    elif e["s"] >= 80:
        parts.append(f"中杆{e['shaft_p']}可以接受")
    elif e["s"] >= 60:
        parts.append(f"中杆{e['shaft_p']}略偏，能打但不最顺手")
    else:
        parts.append(f"中杆{e['shaft_p']}不匹配")
    if e["t"] >= 100:
        parts.append(f"磅数 {fmt_tension(e['tension_p'])} 在上限 {e['limit']} 内")
    elif e["t"] >= 60:
        parts.append(f"磅数 {fmt_tension(e['tension_p'])} 超过上限 {e['limit']}，要降磅用")
    else:
        parts.append(f"磅数 {fmt_tension(e['tension_p'])} 整体高于上限 {e['limit']}")
    if e["over"]:
        parts.append(f"超预算 {e['over_by']:g} 元")
    else:
        parts.append(f"价格 {e['price_d']:g} 元在预算 {need['budget']:g} 元内")
    return "；".join(parts) + "。"


def pick_top3(evals):
    inside = [e for e in evals if not e["over"]]
    picked = inside[:3] if len(inside) >= 3 else inside + [e for e in evals if e["over"]][:3 - len(inside)]
    return picked


# ---------- 屏幕输出 ----------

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

def _head(ws, row, head, fill, box, center):
    from openpyxl.styles import Font
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = Font(bold=True)
        c.fill = fill
        c.alignment = center
        c.border = box


def _styles():
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    thin = Side(style="thin", color="B0B0B0")
    return {
        "head": PatternFill("solid", fgColor="DCE6F1"),
        "red": PatternFill("solid", fgColor="FFC7CE"),
        "yellow": PatternFill("solid", fgColor="FFEB9C"),
        "green": PatternFill("solid", fgColor="E2EFDA"),
        "box": Border(left=thin, right=thin, top=thin, bottom=thin),
        "center": Alignment(horizontal="center", vertical="center"),
        "font": Font,
    }


def write_compare(out, evals, need):
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter
    st = _styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "对比表"
    head = ["排名", "品牌", "型号", "重量", "平衡点", "中杆硬度", "推荐磅数", "价格（元）", "材质",
            "重量匹配", "平衡点匹配", "中杆匹配", "磅数上限", "磅数判定", "参数匹配分",
            "价格分（25%）", "材质分（15%）", "性价比分", "预算"]
    ws.append([f"羽毛球拍对比（需求：{need['level']} / {need['style']} / 预算 {need['budget']:g} 元 / "
               f"力量{need['power']} / {'双打' if need['doubles'] else '单打'}）"])
    ws["A1"].font = st["font"](bold=True, size=12)
    ws.append([DISCLAIM])
    ws.append(head)
    _head(ws, 3, head, st["head"], st["box"], st["center"])
    r0 = 4
    for i, e in enumerate(evals, 1):
        if e["t"] >= 100:
            tjudge = "在上限内"
        elif e["t"] >= 60:
            tjudge = "略超上限"
        else:
            tjudge = "整体超上限"
        ws.append([e["rank"], e["brand"], e["model"], e["weight"], e["balance_p"],
                   e["shaft_p"], fmt_tension(e["tension_p"]), float(e["price_d"]), e["material"],
                   round(e["w"], 0), round(e["b"], 0), round(e["s"], 0), e["limit"], tjudge,
                   round(e["match"], 1), round(e["price_score"], 1), round(e["mat"], 1),
                   round(e["value"], 1),
                   f"超预算 {e['over_by']:g} 元" if e["over"] else "预算内"])
        r = r0 + i - 1
        for j in range(1, len(head) + 1):
            ws.cell(r, j).border = st["box"]
        if i <= 3:
            ws.cell(r, 1).fill = st["green"]
        if e["over"]:
            ws.cell(r, 8).fill = st["yellow"]
            ws.cell(r, 19).fill = st["yellow"]
    for j, w in enumerate([6, 11, 16, 10, 9, 10, 11, 11, 22, 9, 11, 9, 9, 12, 11, 13, 13, 11, 16], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C4"

    ws2 = wb.create_sheet("口径说明")
    ws2["A1"] = "这份对比怎么算的"
    ws2["A1"].font = st["font"](bold=True, size=12)
    notes = [
        ("重量档", "3U 约 85–89g、4U 约 80–84g、5U 约 75–79g；写克数会按这个范围换算成 U"),
        ("重量匹配", f"当前需求推荐 {'/'.join(sorted(evals[0]['allowed']))}；"
                    "新手 4U–5U，进攻 3U–4U，防守 4U–5U，均衡 4U–5U，双打优先 4U；符合 100，差一档 55，差两档 20"),
        ("平衡点匹配", "进攻配头重、防守配头轻、均衡配均衡，双打一律看均衡；命中 100，相邻 60，相反 20"),
        ("中杆匹配", "新手 软 100 / 中 85 / 硬 30；进阶 中 100 / 硬 85 / 软 75；高手 硬 100 / 中 85 / 软 40"),
        ("磅数上限", f"{need['level']}上限 {TENSION_LIMIT[need['level']]} 磅"
                    + ("，力量小再减 2" if need["power"] == "小" else "")
                    + f" = {evals[0]['limit']} 磅；推荐磅数上限不超过它 100 分，只有下限够 60 分，整体超出 0 分"),
        ("参数匹配分", "重量 40% + 平衡点 25% + 中杆 20% + 磅数 15%"),
        ("价格分", "按价格从低到高排名，最便宜 100 分、最贵 0 分，同价同分"),
        ("材质分", "高模量碳纤维 / T1100 / 纳米碳管 100；碳纤维 / 碳素 85；钛 / 玻纤 / 铝合金 55；钢 / 木 35；其他 60"),
        ("性价比分", "参数匹配分 60% + 价格分 25% + 材质分 15%"),
        ("排名", "按性价比分从高到低；同分先看参数匹配分，再看价格"),
        ("超预算", "价格高于预算的行标黄，只在预算列提示，不直接扣分；推荐清单优先预算内的"),
    ]
    for i, (k, v) in enumerate(notes, 3):
        ws2.cell(i, 1, k).font = st["font"](bold=True)
        ws2.cell(i, 2, v)
        ws2.cell(i, 1).border = st["box"]
        ws2.cell(i, 2).border = st["box"]
        from openpyxl.styles import Alignment
        ws2.cell(i, 2).alignment = Alignment(vertical="top", wrap_text=True)
    ws2.column_dimensions["A"].width = 14
    ws2.column_dimensions["B"].width = 92
    wb.save(str(out))


def write_top(out, picks, evals, need):
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter
    st = _styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "推荐清单"
    head = ["名次", "品牌", "型号", "重量", "平衡点", "中杆硬度", "推荐磅数",
            "价格（元）", "性价比分", "参数匹配分", "推荐理由"]
    ws.append([f"推荐前 {len(picks)}（{need['level']} / {need['style']} / 预算 {need['budget']:g} 元）"])
    ws["A1"].font = st["font"](bold=True, size=12)
    ws.append(head)
    _head(ws, 2, head, st["head"], st["box"], st["center"])
    for i, e in enumerate(picks, 1):
        ws.append([i, e["brand"], e["model"], e["weight"], e["balance_p"], e["shaft_p"],
                   fmt_tension(e["tension_p"]), float(e["price_d"]), round(e["value"], 1),
                   round(e["match"], 1), make_reason(e, need)])
        r = 2 + i
        for j in range(1, len(head) + 1):
            ws.cell(r, j).border = st["box"]
        if e["over"]:
            ws.cell(r, 8).fill = st["yellow"]
    for j, w in enumerate([6, 11, 16, 10, 9, 10, 11, 11, 11, 12, 78], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C3"

    ws2 = wb.create_sheet("怎么选")
    ws2["A1"] = "拿到清单以后"
    ws2["A1"].font = st["font"](bold=True, size=12)
    lines = [
        "先看重量：差一档以上、或者推荐磅数整体高于你的上限的，直接划掉。",
        "再看平衡点：进攻要头重、防守要头轻；双打优先 4U 均衡，挥速快、网前转换轻。",
        "中杆硬度宁软勿硬：新手用硬杆容易打不动、伤手腕，力量小的更明显。",
        "价格分只反映同一批候选里的相对便宜，不等于质量；材质分只看标称，不替代试打。",
        "最后一定要试打：同样的参数，不同品牌手感差别很大，线、磅数、手胶也会改变平衡。",
        "这份清单只按表里的参数算，选拍最终以自己试打的感觉为准。",
    ]
    for i, t in enumerate(lines, 3):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 90
    wb.save(str(out))


def write_summary(out, evals, need, picks):
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter
    st = _styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "总览"
    ws.append(["项目", "内容"])
    _head(ws, 1, ["项目", "内容"], st["head"], st["box"], st["center"])
    prices = [e["price_d"] for e in evals]
    inside = [e for e in evals if not e["over"]]
    rows = [
        ("水平", need["level"]),
        ("打法", need["style"]),
        ("预算（元）", f"{need['budget']:g}"),
        ("力量", need["power"]),
        ("是否双打", "是" if need["doubles"] else "否"),
        ("候选球拍", f"{len(evals)} 款"),
        ("预算内", f"{len(inside)} 款"),
        ("超预算", f"{len(evals) - len(inside)} 款"),
        ("价格区间（元）", f"{min(prices):g} – {max(prices):g}"),
        ("平均价（元）", f"{sum(prices) / len(prices):.0f}"),
        ("推荐第一名", f"{picks[0]['brand']} {picks[0]['model']}（{picks[0]['price_d']:g} 元，"
                     f"性价比 {picks[0]['value']:.1f}）" if picks else "—"),
        ("口径", DISCLAIM),
    ]
    for i, (k, v) in enumerate(rows, 2):
        ws.cell(i, 1, k).font = st["font"](bold=True)
        ws.cell(i, 2, v)
        ws.cell(i, 1).border = st["box"]
        ws.cell(i, 2).border = st["box"]
    ws.column_dimensions["A"].width = 16
    ws.column_dimensions["B"].width = 84

    ws2 = wb.create_sheet("按打法")
    head = ["打法", "推荐重量", "目标平衡点", "最匹配型号", "匹配分", "全批平均匹配分", "预算内可选"]
    ws2.append(head)
    _head(ws2, 1, head, st["head"], st["box"], st["center"])
    for i, style in enumerate(STYLES, 2):
        ranked = evaluate(evals, need, use_style=style)
        allowed = "/".join(sorted(ranked[0]["allowed"]))
        avg = sum(x["match"] for x in ranked) / len(ranked)
        inside_n = sum(1 for x in ranked if not x["over"])
        ws2.append([style, allowed, balance_target(style, need["doubles"]),
                    f"{ranked[0]['brand']} {ranked[0]['model']}", round(ranked[0]["match"], 1),
                    round(avg, 1), inside_n])
        for j in range(1, len(head) + 1):
            ws2.cell(i, j).border = st["box"]
    for j, w in enumerate([8, 14, 12, 28, 10, 16, 12], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    wb.save(str(out))


# ---------- 体检 ----------

def bad_rows(issues):
    return [{"row": r, "lv": lv, "what": w, "fix": fx} for r, lv, w, fx in issues]


def write_health(out, title, rows):
    from openpyxl import Workbook
    st = _styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "体检表"
    ws.append([title])
    ws["A1"].font = st["font"](bold=True, size=12)
    head = ["行号", "级别", "问题", "怎么改"]
    ws.append(head)
    _head(ws, 2, head, st["head"], st["box"], st["center"])
    if not rows:
        ws.append(["—", "✔", "没发现问题", "可以直接跑主命令"])
    for i, p in enumerate(rows, 3):
        ws.append([p["row"] or "—", p["lv"], p["what"], p["fix"]])
        fill = st["red"] if p["lv"] == "✘" else st["yellow"]
        for j in range(1, 5):
            ws.cell(i, j).border = st["box"]
            ws.cell(i, j).fill = fill
    ws.column_dimensions["A"].width = 8
    ws.column_dimensions["B"].width = 8
    ws.column_dimensions["C"].width = 46
    ws.column_dimensions["D"].width = 46
    wb.save(str(out))


def validate_file(f):
    sheets = read_sheets(f)
    for name, rows in sheets:
        hrow, cols = find_header(rows, CAND_ALIASES, CAND_ORDER, must=("model", "price"))
        if hrow is not None:
            missing = [CAND_NAME[r] for r in CAND_ORDER if r not in cols]
            if missing:
                raise hk.UserError(f"「{name}」缺这些列：{'、'.join(missing)}")
            cands = [parse_cand_row(r, cols, i + 1) for i, r in iter_rows_after(rows, hrow)]
            seen = {}
            for c in cands:
                if blank(c["model"]):
                    continue
                key = norm(c["model"])
                if key in seen:
                    for x in (seen[key], c):
                        x["issues"].append((x["row"], "✘", f"型号重复（{c['model']}）",
                                            "同一型号只能出现一次"))
                else:
                    seen[key] = c
            issues = hard_issues(cands)
            return f"候选球拍表「{name}」（{len(cands)} 款）", bad_rows(issues), len(cands)
    for name, rows in sheets:
        hrow, cols = find_header(rows, NEED_ALIASES, NEED_ORDER, must=("level", "budget"))
        if hrow is not None:
            missing = [NEED_NAME[r] for r in NEED_ORDER if r not in cols]
            if missing:
                raise hk.UserError(f"「{name}」缺这些列：{'、'.join(missing)}")
            try:
                load_need(f)
            except hk.UserError as e:
                text = str(e)
                return f"选拍需求表「{name}」", [{"row": None, "lv": "✘", "what": text,
                                               "fix": "按表头逐项填清楚"}], 1
            return f"选拍需求表「{name}」", [], 1
    raise hk.UserError("这个文件既不像选拍需求表，也不像候选球拍表："
                       "需求表要有「水平」「预算」，候选表要有「型号」「价格」")


# ---------- 命令 ----------

def cmd_report(a):
    need_f = hk.need_file(a.need, ".xlsx", ".xlsm", ".csv")
    cand_f = hk.need_file(a.cands, ".xlsx", ".xlsm", ".csv")
    need = load_need(need_f, a.need_sheet)
    cand_sheet, cands = load_cands(cand_f, a.cand_sheet)
    raise_if_bad(cand_sheet, cands)
    evals = evaluate(cands, need)
    picks = pick_top3(evals)

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls1 = hk.new_path(out_dir / "对比表.xlsx")
    xls2 = hk.new_path(out_dir / "推荐清单.xlsx")
    xls3 = hk.new_path(out_dir / "汇总.xlsx")
    write_compare(xls1, evals, need)
    write_top(xls2, picks, evals, need)
    write_summary(xls3, evals, need, picks)

    print(f"读需求：{need_f.name}（工作表「{need['sheet']}」）")
    print(f"读候选：{cand_f.name}（工作表「{cand_sheet}」，{len(cands)} 款）")
    print(f"需求：{need['level']} / {need['style']} / 预算 {need['budget']:g} 元 / "
          f"力量{need['power']} / {'双打' if need['doubles'] else '单打'}")
    print(f"推荐重量 {'/'.join(sorted(evals[0]['allowed']))}，目标平衡点 {evals[0]['target']}，"
          f"磅数上限 {evals[0]['limit']} 磅")
    print("\n前 3：")
    rows = [[i, f"{e['brand']} {e['model']}", e["weight"], e["balance_p"], e["shaft_p"],
             f"{e['price_d']:g}", f"{e['match']:.1f}", f"{e['value']:.1f}",
             "超预算" if e["over"] else "预算内"] for i, e in enumerate(picks, 1)]
    print_table(["#", "型号", "重量", "平衡点", "中杆", "价格", "匹配", "性价比", "预算"], rows)
    over = sum(1 for e in evals if e["over"])
    print(f"\n共 {len(evals)} 款，预算内 {len(evals) - over} 款，超预算 {over} 款。")
    print("\n已生成：")
    print(f"  {xls1}\n    逐拍参数匹配 + 性价比分 + 排名（前 3 标绿、超预算标黄）")
    print(f"  {xls2}\n    推荐前 3 + 推荐理由 + 试打提示")
    print(f"  {xls3}\n    总览 + 按打法（进攻/防守/均衡各自最匹配的型号）")
    print("\n同名文件不覆盖，会自动加 _2。")
    return 0


def cmd_check(a):
    if a.file:
        f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
        title, issues, count = validate_file(f)
        out = hk.new_path((Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()) / "体检表.xlsx")
        write_health(out, f"{title} 体检", issues)
        print(f"体检：{f.name} —— {title}")
        if issues:
            for p in issues[:12]:
                where = f"第 {p['row']} 行" if p["row"] else "表"
                print(f"  {p['lv']} {where}　{p['what']}（{p['fix']}）")
            if len(issues) > 12:
                print(f"  （还有 {len(issues) - 12} 条，见体检表）")
            print(f"\n在 {out} 里。改完再跑体检；✘ 必须先改，主命令才跑得动。")
            return 0
        print(f"  ✔ 没发现 ✘ 问题（共 {count} 行），可以直接跑主命令。")
        print(f"\n体检表已存：{out}")
        return 0

    print("内置例子自检（羽毛球拍选型对比）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    print("\n例子 1：需求解析与推荐档位")
    ok(parse_level("进阶") == "进阶" and parse_level("初学") == "新手" and parse_level("高级") == "高手",
       "水平 进阶 / 初学 / 高级 → 进阶 / 新手 / 高手")
    ok(parse_style("进攻") == "进攻" and parse_style("防守") == "防守" and parse_style("平衡") == "均衡",
       "打法 进攻 / 防守 / 平衡 → 进攻 / 防守 / 均衡")
    ok(allowed_weights("新手", "进攻", False) == {"4U"}, "新手 + 进攻 → 4U（4U–5U 与 3U–4U 取交集）")
    ok(allowed_weights("进阶", "进攻", False) == {"3U", "4U"}, "进阶 + 进攻 → 3U/4U")
    ok(allowed_weights("新手", "均衡", True) == {"4U"}, "双打 → 只留 4U")
    ok(balance_target("进攻", False) == "头重" and balance_target("进攻", True) == "均衡",
       "进攻看头重，双打看均衡")
    ok(tense_limit("进阶", "中") == 27 and tense_limit("进阶", "小") == 25,
       "磅数上限：进阶 27，力量小再减 2 = 25")

    print("\n例子 2：重量、平衡点、磅数、价格的读法")
    ok(parse_weight("4U") == "4U" and parse_weight("83g") == "4U" and parse_weight("85-89g") == "3U",
       "4U / 83g / 85-89g → 4U / 4U / 3U")
    ok(parse_weight("超轻") is None, "「超轻」认不出 → 返回空，报 ✘")
    ok(parse_balance("头重") == "头重" and parse_balance("拍头轻") == "头轻" and parse_balance("平衡") == "均衡",
       "头重 / 拍头轻 / 平衡 → 头重 / 头轻 / 均衡")
    ok(parse_shaft("偏硬") == "硬" and parse_shaft("适中") == "中" and parse_shaft("偏软") == "软",
       "偏硬 / 适中 / 偏软 → 硬 / 中 / 软")
    ok(parse_tension("26-28") == (26.0, 28.0) and parse_tension("24") == (24.0, 24.0),
       "26-28 / 24 → (26,28) / (24,24)")
    ok(parse_money("￥899") == Decimal("899") and parse_money("1,099元") == Decimal("1099"),
       "￥899 / 1,099元 → 899 / 1099")

    print("\n例子 3：四款候选打分（进阶 / 进攻 / 预算 800 / 力量中）")
    need = {"level": "进阶", "style": "进攻", "budget": Decimal("800"),
            "power": "中", "doubles": False}

    def C(brand, model, weight, bal, shaft, tension, price, mat="碳纤维"):
        return {"brand": brand, "model": model, "weight": weight, "weight_u": parse_weight(weight),
                "balance": bal, "balance_p": parse_balance(bal), "shaft": shaft,
                "shaft_p": parse_shaft(shaft), "tension": tension, "tension_p": parse_tension(tension),
                "price": price, "price_d": Decimal(str(price)), "material": mat,
                "mat_score": material_score(mat), "row": 2, "issues": []}

    cands = [
        C("甲", "A", "4U", "头重", "硬", "26", 799, "高模量碳纤维"),
        C("乙", "B", "4U", "均衡", "中", "24", 899),
        C("丙", "C", "3U", "头轻", "软", "30", 500),
        C("丁", "D", "5U", "头重", "中", "24", 300),
    ]
    ev = {e["model"]: e for e in evaluate(cands, need)}
    ok(abs(ev["A"]["match"] - 97.0) < 1e-9,
       f"A 匹配 = 40+25+17+15 = {ev['A']['match']:.1f}（应 97.0）")
    ok(abs(ev["B"]["match"] - 90.0) < 1e-9,
       f"B 匹配 = 40+15+20+15 = {ev['B']['match']:.1f}（应 90.0）")
    ok(abs(ev["C"]["match"] - 60.0) < 1e-9,
       f"C 匹配 = 40+5+15+0 = {ev['C']['match']:.1f}（应 60.0，磅数整体超 27）")
    ok(abs(ev["D"]["match"] - 82.0) < 1e-9,
       f"D 匹配 = 22+25+20+15 = {ev['D']['match']:.1f}（应 82.0，5U 差一档）")
    ok(abs(ev["D"]["price_score"] - 100.0) < 1e-9 and abs(ev["A"]["price_score"] - 33.3333) < 0.001,
       f"价格分：最便宜 D 100，A 排第 3 → {ev['A']['price_score']:.1f}（应 33.3）")
    ok(abs(ev["D"]["value"] - 86.95) < 0.05,
       f"D 性价比 = 49.2+25+12.75 = {ev['D']['value']:.2f}（应 86.95）")
    ok([e["model"] for e in evaluate(cands, need)] == ["D", "A", "B", "C"],
       "排序 D(86.95) > A(79.28) > B(66.75) > C(65.42)")
    ok(ev["B"]["over"] is True and ev["A"]["over"] is False, "899 > 800 标超预算，799 不标")
    ok(ev["A"]["price_rank"] == 3 and ev["C"]["price_rank"] == 2, "价格排名：D1 C2 A3 B4")

    print("\n例子 4：校验能拦住坏数据")
    bad = C("戊", "E", "超轻", "头重", "中", "24", 0)
    c_issues = parse_cand_row(["戊", "E", "超轻", "头重", "中", "24", 0, "碳纤维"],
                              {r: i for i, r in enumerate(CAND_ORDER)}, 9)
    ok(any("重量写法认不出" in i[2] for i in c_issues["issues"]), "重量「超轻」→ 报 ✘")
    out_of = parse_cand_row(["己", "F", "4U", "头重", "中", "17", 699, "碳纤维"],
                            {r: i for i, r in enumerate(CAND_ORDER)}, 10)
    ok(any("磅数越界" in i[2] for i in out_of["issues"]), "磅数 17 → 报 ✘ 越界")
    money = parse_cand_row(["庚", "G", "4U", "头重", "中", "24", -1, "碳纤维"],
                           {r: i for i, r in enumerate(CAND_ORDER)}, 11)
    ok(any("价格不是正数" in i[2] for i in money["issues"]), "价格 −1 → 报 ✘")
    ok(parse_balance("中杆硬") is None, "平衡点写了「中杆硬」→ 认不出，报 ✘")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：档位、交集、磅数上限、重量/平衡点/磅数/价格读法、四项匹配分、"
          "价格分、性价比分、排序、超预算、坏数据拦截都对。")
    return 0


SAMPLE_NEED = ["进阶", "进攻", 800, "中", "否"]
SAMPLE_CANDS = [
    ("尤尼克斯", "天斧77", "4U", "头重", "中", "26-28", 1099, "高模量碳纤维"),
    ("尤尼克斯", "弓箭11", "4U", "均衡", "中", "24-26", 899, "碳纤维"),
    ("尤尼克斯", "疾光800", "4U", "头轻", "中", "23-25", 959, "高模量碳纤维"),
    ("李宁", "风刃900", "3U", "头重", "硬", "25-27", 799, "高模量碳纤维"),
    ("李宁", "雷霆80", "4U", "头重", "中", "24-26", 699, "碳纤维"),
    ("李宁", "风刃500", "5U", "头重", "软", "22-24", 299, "碳纤维"),
    ("维克多", "神速90K", "4U", "均衡", "硬", "24-27", 649, "碳纤维"),
    ("维克多", "极速12", "4U", "头轻", "中", "23-25", 549, "碳纤维"),
    ("维克多", "龙牙之刃", "4U", "头重", "硬", "27-29", 1280, "高模量碳纤维"),
    ("凯胜", "100Ti", "3U", "头重", "硬", "26-28", 459, "碳纤维"),
    ("川崎", "穿越8.0", "4U", "均衡", "软", "22-24", 359, "碳素"),
    ("川崎", "大师900", "3U", "均衡", "中", "25-27", 429, "碳纤维"),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out_dir = Path(a.out).expanduser() if a.out else Path.cwd()
    if out_dir.suffix.lower() == ".xlsx":
        out_dir = out_dir.parent
    need_out = hk.new_path(out_dir / "选拍需求.xlsx")
    cand_out = hk.new_path(out_dir / "候选球拍.xlsx")

    head_fill = PatternFill("solid", fgColor="DCE6F1")

    wb = Workbook()
    ws = wb.active
    ws.title = "选拍需求"
    ws["A1"] = "选拍需求（示例，改这一行就行）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["水平", "打法", "预算元", "力量", "是否双打"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for j, v in enumerate(SAMPLE_NEED, 1):
        ws.cell(4, j, v)
    for j, w in enumerate([12, 10, 12, 10, 12], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("说明")
    ws2["A1"] = "这一份怎么用"
    ws2["A1"].font = Font(bold=True, size=12)
    for i, t in enumerate([
        "水平写 新手 / 进阶 / 高手；打法写 进攻 / 防守 / 均衡；力量写 小 / 中 / 大；是否双打写 是 / 否。",
        "预算元写正数，超过预算的球拍在对比表里标黄，不会被直接删掉。",
        "示例是 进阶 + 进攻 + 预算 800 + 力量中 + 单打。",
        "改完跑主命令，两份表一起读。",
    ], 3):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 84
    wb.save(str(need_out))

    wb = Workbook()
    ws = wb.active
    ws.title = "候选球拍"
    ws["A1"] = "候选球拍（示例，品牌和型号是真的，参数是编的，只为演示）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["品牌", "型号", "重量", "平衡点", "中杆硬度", "推荐磅数", "价格", "材质"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(SAMPLE_CANDS, 4):
        for j, v in enumerate(r, 1):
            ws.cell(i, j, v)
    for j, w in enumerate([12, 14, 9, 10, 10, 11, 9, 18], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("说明")
    ws2["A1"] = "示例里故意放的情况"
    ws2["A1"].font = Font(bold=True, size=12)
    for i, t in enumerate([
        "12 款球拍，价格 299–1280 元，预算 800 元：4 款超预算，会被标黄。",
        "重量覆盖 3U / 4U / 5U；平衡点覆盖头重 / 均衡 / 头轻；中杆覆盖软 / 中 / 硬。",
        "天斧77 推荐磅数 26–28，超过进阶上限 27，参数匹配里按「略超」扣分。",
        "龙牙之刃 27–29 整体高于上限，磅数这一项 0 分，演示高磅拍怎么处理。",
        "所有参数都是编的，不是厂家规格；真要买按官方标称和自己的试打感觉来。",
    ], 3):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 82
    wb.save(str(cand_out))

    print(f"已存：{need_out}（选拍需求 1 条）")
    print(f"已存：{cand_out}（候选球拍 {len(SAMPLE_CANDS)} 款）")
    print("\n接着跑：")
    print(f"  racket.py report \"{need_out.name}\" \"{cand_out.name}\"")
    print("  racket.py check（内置例子自检）")
    print("  racket.py check 候选球拍.xlsx（体检并出体检表）")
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
    print("只用 openpyxl 和标准库，不需要 pandas、numpy。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="racket.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("report", help="出对比表、推荐清单、汇总三份 Excel")
    c.add_argument("need", help="选拍需求表（xlsx/csv），工作表「选拍需求」")
    c.add_argument("cands", help="候选球拍表（xlsx/csv），工作表「候选球拍」")
    c.add_argument("--need-sheet", help="需求表在 Excel 的第几张表")
    c.add_argument("--cand-sheet", help="候选表在 Excel 的第几张表")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="不带文件=内置例子自检；带文件=体检并出体检表")
    c.add_argument("file", nargs="?", help="要体检的 xlsx/csv（需求表或候选表）")
    c.add_argument("--out-dir", help="体检表输出到哪个目录（默认当前目录）")

    c = s.add_parser("sample", help="造示例：选拍需求 1 条 + 候选球拍 12 款")
    c.add_argument("--out", help="存到哪个目录（默认当前目录）")
    return hk.run(p, {"report": cmd_report, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
