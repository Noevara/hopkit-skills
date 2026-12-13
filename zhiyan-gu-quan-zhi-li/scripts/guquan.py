"""股权结构与转让税务自查：读股权结构表（股东、类型、出资额、持股比例、实缴、入股日期）和
转让记录表（日期、转让方、受让方、转让份额、转让价格、净资产、是否关联方），核对持股比例
= 出资额 ÷ 出资合计、合计 100%、转让份额不超持股、受让方在股东名单，按净资产份额判低价转让
（默认 70%），算印花税（万分之五）和自然人转让个税（20%，原值按实缴比例），标关联方、平价和
0 元转让，查出资本为负、比例为负、日期倒挂。出股权结构表、转让自查表、风险清单三份 Excel。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
from datetime import date, datetime, timedelta
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("股权自查只按两张表里的数字算，对照的是个人所得税、印花税和股权转让的常用口径；"
            "净资产是否公允、原值凭证是否齐全、关联交易是否被核定，以税务机关和评估机构为准，"
            "这里不是审计意见，也不是法律意见，不能代替税务申报。")

D0 = Decimal(0)
STAMP_RATE = Decimal("0.0005")     # 印花税 万分之五（0.05%）
PIT_RATE = Decimal("0.20")         # 自然人转让财产所得 20%
PROP_TOL = Decimal("0.01")         # 比例差超过 0.01 个百分点就报

# ---------- 表头 ----------

SH_ALIASES = {
    "name": ("股东", "股东名称", "股东姓名", "出资人", "投资人", "股东全称", "名称"),
    "kind": ("类型", "股东类型", "股东性质", "主体类型", "性质", "身份"),
    "capital": ("出资额", "认缴出资额", "认缴出资", "出资", "认缴额", "注册资本", "出资额万元"),
    "ratio": ("持股比例", "股权比例", "出资比例", "比例", "持股", "股份比例", "认缴比例"),
    "paid": ("实缴", "实缴出资额", "实缴资本", "实缴金额", "实际出资", "已实缴"),
    "since": ("入股日期", "出资日期", "认缴日期", "投资日期", "取得日期", "入股时间", "股东登记日期"),
}
SH_ORDER = ["name", "kind", "capital", "ratio", "paid", "since"]
SH_LABEL = {"name": "股东", "kind": "类型", "capital": "出资额", "ratio": "持股比例",
            "paid": "实缴", "since": "入股日期"}

TR_ALIASES = {
    "date": ("日期", "转让日期", "交易日", "签约日期", "协议日期", "交割日期", "工商变更日期"),
    "from": ("转让方", "出让方", "转让股东", "出让人", "卖方", "转出方"),
    "to": ("受让方", "受让人", "受让股东", "买方", "买入方", "转入方"),
    "share": ("转让份额", "份额", "转让出资额", "转让股数", "转让比例", "出让份额"),
    "price": ("转让价格", "转让价", "价格", "转让价款", "成交价", "交易价格", "转让金额"),
    "nav": ("净资产", "净资产总额", "转让时净资产", "公司净资产", "所有者权益", "评估净资产"),
    "related": ("是否关联方", "关联方", "关联关系", "是否关联", "关联交易", "关联方交易"),
    "new": ("是否新增", "新增", "是否新增股东", "新增股东"),
}
TR_ORDER = ["date", "from", "to", "share", "price", "nav", "related", "new"]
TR_LABEL = {"date": "日期", "from": "转让方", "to": "受让方", "share": "转让份额",
            "price": "转让价格", "nav": "净资产", "related": "是否关联方", "new": "是否新增"}

YES = ("是", "有", "对", "y", "yes", "true", "1", "√", "关联", "关联方", "新增")
NO = ("否", "无", "没有", "不是", "n", "no", "false", "0", "×", "非关联", "非关联方")


def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    s = s.replace("（", "").replace("）", "")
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


def find_header(rows, aliases, order, need):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, aliases, order)
        sc = -1 if any(k not in cols for k in need) else len(cols)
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
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float, Decimal)):
        return Decimal(str(v))
    s = str(v).strip().replace(",", "").replace("，", "").replace(" ", "")
    if not s:
        return None
    m = re.fullmatch(r"(?P<n>[+-]?\d+(?:\.\d+)?)\s*(?P<u>万|亿)?(?:元)?", s)
    if not m:
        return None
    x = Decimal(m.group("n"))
    if m.group("u") == "亿":
        x *= Decimal("10000")
    return x


def parse_ratio(v):
    """持股比例：60、60%、0.6 都认，后面统一归一化。"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float, Decimal)):
        return Decimal(str(v))
    s = str(v).strip().replace(" ", "")
    if not s:
        return None
    m = re.fullmatch(r"(?P<n>[+-]?\d+(?:\.\d+)?)\s*%?", s)
    return Decimal(m.group("n")) if m else None


def parse_date(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, (int, float, Decimal)):
        x = int(v)
        if 19000101 <= x <= 21001231:
            try:
                return date(x // 10000, x // 100 % 100, x % 100)
            except ValueError:
                return None
        if 20000 <= x <= 80000:
            return date(1899, 12, 30) + timedelta(days=x)
        return None
    s = str(v).strip()
    m = re.search(r"(?P<y>\d{4})\s*[-/.年]\s*(?P<m>\d{1,2})\s*[-/.月]\s*(?P<d>\d{1,2})\s*日?", s)
    if m:
        try:
            return date(int(m.group("y")), int(m.group("m")), int(m.group("d")))
        except ValueError:
            return None
    m = re.fullmatch(r"(?P<y>\d{4})(?P<m>\d{2})(?P<d>\d{2})", s)
    if m:
        try:
            return date(int(m.group("y")), int(m.group("m")), int(m.group("d")))
        except ValueError:
            return None
    return None


def parse_yes(v):
    if v is None or isinstance(v, bool):
        return bool(v) if isinstance(v, bool) else None
    if isinstance(v, (int, float)):
        return bool(v)
    t = norm(v)
    if not t:
        return None
    if t in NO or t.startswith("非关联") or t.startswith("不关联"):
        return False
    if t in YES:
        return True
    return None


def kind_norm(v):
    t = norm(v)
    if not t:
        return None
    if t in ("自然人", "个人", "境内自然人", "中国自然人") or "自然人" in t or t == "个人股东":
        return "自然人"
    if t in ("企业", "法人", "公司", "法人股东", "企业法人", "机构") or "企业" in t or "法人" in t or "公司" in t:
        return "企业"
    return None


# ---------- 读两张表 ----------

def load_structure(f, sheet=None):
    books = open_book(f, sheet)
    best = (-1, None, None, None, {})
    for name, rows in books:
        hrow, cols, sc = find_header(rows, SH_ALIASES, SH_ORDER, ("name", "capital"))
        if sc > best[0]:
            best = (sc, name, rows, hrow, cols)
    sc, sheet_name, rows, hrow, cols = best
    if hrow is None:
        raise hk.UserError("没找到股权结构表头：表头里至少要有「股东」「出资额」，"
                           "表头放在前几行，别合并单元格")
    miss = [SH_LABEL[k] for k in ("name", "capital", "ratio") if k not in cols]
    if miss:
        raise hk.UserError(f"「{sheet_name}」里缺这些列：{'、'.join(miss)}；"
                           "跑 sample 看示例表怎么填，列名对不上就改成示例里的写法")
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        name = str(g("name") or "").strip()
        if not name or name.startswith(("合计", "小计", "总计")):
            continue
        out.append({"row": i + 1, "name": name, "kind_raw": str(g("kind") or "").strip(),
                    "kind": kind_norm(g("kind")), "capital": parse_num(g("capital")),
                    "ratio_fill": parse_ratio(g("ratio")), "paid": parse_num(g("paid")),
                    "since": parse_date(g("since")),
                    "raw_ratio": str(g("ratio") or "").strip()})
    if not out:
        raise hk.UserError(f"「{sheet_name}」里只有表头，没有股东行；先跑 sample 看看表该怎么填")
    # 比例填成 0.6 的，按百分数归一化（只有全部都不超过 1、且合计不超过 1.5 时才动）
    fills = [h["ratio_fill"] for h in out if h["ratio_fill"] is not None]
    if fills and max(fills) <= Decimal("1.0001") and sum(fills) <= Decimal("1.5") \
            and not any("%" in h["raw_ratio"] for h in out):
        for h in out:
            if h["ratio_fill"] is not None:
                h["ratio_fill"] = h["ratio_fill"] * 100
    return f, sheet_name, out, cols


def load_transfers(f, sheet=None):
    books = open_book(f, sheet)
    best = (-1, None, None, None, {})
    for name, rows in books:
        hrow, cols, sc = find_header(rows, TR_ALIASES, TR_ORDER, ("from", "to", "share", "price"))
        if sc > best[0]:
            best = (sc, name, rows, hrow, cols)
    sc, sheet_name, rows, hrow, cols = best
    if hrow is None:
        raise hk.UserError("没找到转让记录表头：表头里至少要有「转让方」「受让方」「转让份额」「转让价格」，"
                           "表头放在前几行，别合并单元格")
    miss = [TR_LABEL[k] for k in ("date", "share", "price", "nav") if k not in cols]
    if miss:
        raise hk.UserError(f"「{sheet_name}」里缺这些列：{'、'.join(miss)}；"
                           "跑 sample 看示例表怎么填，列名对不上就改成示例里的写法")
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        frm = str(g("from") or "").strip()
        if not frm or frm.startswith(("合计", "小计", "总计")):
            continue
        to = str(g("to") or "").strip()
        out.append({"row": i + 1, "date": parse_date(g("date")),
                    "raw_date": str(g("date") or "").strip(), "from": frm, "to": to,
                    "share": parse_num(g("share")), "price": parse_num(g("price")),
                    "nav": parse_num(g("nav")),
                    "related": parse_yes(g("related")),
                    "to_new": bool(parse_yes(g("new"))) or "新增" in to,
                    "raw_share": str(g("share") or "").strip(),
                    "raw_price": str(g("price") or "").strip()})
    if not out:
        raise hk.UserError(f"「{sheet_name}」里只有表头，没有转让记录；先跑 sample 看看表该怎么填")
    return f, sheet_name, out, cols


# ---------- 计算 ----------

def money(x):
    return "—" if x is None else f"{x.quantize(Decimal('0.01'), rounding=ROUND_HALF_UP):,}"


def money_y(x):
    """万元 → 元"""
    if x is None:
        return None
    return (x * 10000).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def pct(x):
    if x is None:
        return "—"
    return f"{x.quantize(Decimal('0.01'), rounding=ROUND_HALF_UP)}%"


def analyze_structure(holders):
    issues = []

    def add(lv, h, kind, what, fix):
        issues.append({"lv": lv, "who": h.get("name") if h else "股权结构",
                       "row": h.get("row") if h else None, "kind": kind, "what": what, "fix": fix})

    total_cap = sum((h["capital"] or D0 for h in holders), D0)
    total_paid = sum((h["paid"] or D0 for h in holders), D0)
    rows = []
    seen = {}
    for h in holders:
        cap = h["capital"] if h["capital"] is not None else D0
        paid = h["paid"] if h["paid"] is not None else None
        if h["capital"] is None:
            add("⚠", h, "缺数", "出资额没填，按 0 算", "补上认缴出资额（万元）；比例、份额、原值都要用它")
        if cap < 0:
            add("✘", h, "出资为负", f"出资额是负数：{money(cap)} 万元",
                "负数多半是填反了或金额单位不对，改成实际认缴额")
        if h["ratio_fill"] is not None and h["ratio_fill"] < 0:
            add("✘", h, "比例为负", f"持股比例是负数：{pct(h['ratio_fill'])}", "持股比例不能为负，按出资额重算")
        if h["ratio_fill"] is None:
            add("⚠", h, "缺数", "持股比例没填", "填持股比例，或者留空让工具按出资额算")
        if paid is not None and paid < 0:
            add("✘", h, "出资为负", f"实缴是负数：{money(paid)} 万元", "实缴不能为负，改成实际到账金额")
        if paid is not None and h["capital"] is not None and paid > cap:
            add("⚠", h, "实缴超认缴", f"实缴 {money(paid)} 万元 > 出资额 {money(cap)} 万元",
                "实缴不该超过认缴，核对是不是把资本公积、借款算进去了")
        if paid is None:
            add("⚠", h, "缺数", "实缴没填，个税原值按全额出资算", "补实缴金额；没实缴就写 0，别留空")
        if h["since"] is None:
            add("·", h, "缺数", "入股日期没填，日期倒挂查不了", "补入股日期（工商登记或增资协议日期）")
        if h["kind"] is None:
            add("⚠", h, "类型认不出", f"股东类型认不出：{h['kind_raw'] or '（空）'}，个税按企业处理",
                "填「自然人」或「企业」；自然人转让才要算 20% 个税")
        if h["name"] in seen:
            add("✘", h, "同名股东", f"股东「{h['name']}」重复出现（第 {seen[h['name']]} 行也有）",
                "同一股东只留一行；分批出资的合并写，或用股东全称区分")
        else:
            seen[h["name"]] = h["row"]

        calc = (cap / total_cap * 100) if total_cap else None
        diff = (h["ratio_fill"] - calc) if (h["ratio_fill"] is not None and calc is not None) else None
        status = "合理"
        if diff is not None and abs(diff) > PROP_TOL:
            status = "不平"
            add("✘", h, "比例不平",
                f"填写 {pct(h['ratio_fill'])}，按出资算 {pct(calc)}，差 {pct(abs(diff))}",
                "持股比例 = 出资额 ÷ 出资合计，差超过 0.01 个百分点就得改，改到两边对得上")
        paid_ratio = (paid / cap * 100) if (paid is not None and cap) else None
        rows.append({"h": h, "capital": cap, "paid": paid, "paid_ratio": paid_ratio,
                     "calc": calc, "diff": diff, "status": status})

    sum_fill = sum((h["ratio_fill"] or D0 for h in holders), D0)
    if total_cap <= 0:
        add("✘", None, "出资为负", f"出资合计是 {money(total_cap)} 万元，算不出比例",
            "出资合计要大于 0；负数、零会把所有比例算乱")
    elif abs(sum_fill - 100) > PROP_TOL:
        add("✘", None, "合计非 100%", f"填写比例合计 {pct(sum_fill)}，应为 100%",
            "把各股东持股比例补齐或按出资额重算，合计必须正好 100%")
    return rows, issues, {"total_cap": total_cap, "total_paid": total_paid, "sum_fill": sum_fill}


def analyze_transfers(holders, transfers, low_ratio):
    issues = []

    def add(lv, t, kind, what, fix):
        issues.append({"lv": lv, "who": f"{t['from']} → {t['to']}", "row": t["row"],
                       "kind": kind, "what": what, "fix": fix})

    total_cap = sum((h["capital"] or D0 for h in holders), D0)
    hmap = {h["name"]: h for h in holders}
    transferred = {}
    rows = []
    for t in transfers:
        h = hmap.get(t["from"])
        share = t["share"]
        price = t["price"]
        nav = t["nav"]
        if t["date"] is None:
            add("⚠", t, "日期缺失", f"转让日期认不出：{t['raw_date'] or '（空）'}",
                "填 2026-03-01 这种日期，也认 20260301 和 Excel 日期")
        if h is None:
            add("✘", t, "转让方不在名单", f"转让方「{t['from']}」不在股东名单里",
                "转让方必须先是股东；改名、继承、代持还原的，先在股权结构表里补一行")
        if not t["to"]:
            add("✘", t, "缺受让方", "没写受让方", "补受让方姓名/名称")
        elif t["to"] not in hmap and not t["to_new"]:
            add("✘", t, "受让方不在名单",
                f"受让方「{t['to']}」不在股东名单，也没标新增",
                "新股东在受让方后面写「（新增）」或加一列「是否新增」填是；已有股东按名单上的全称写")
        if t["to"] == t["from"] and t["to"]:
            add("⚠", t, "自我转让", "转让方和受让方是同一个人", "核对是不是写反了；自己转给自己不用登记")
        if share is None or share <= 0:
            add("✘", t, "份额不对", f"转让份额认不出或不是正数：{t['raw_share'] or '（空）'}",
                "转让份额按万元填正数；份额和价格单位要一致")
            share = D0
        elif h is not None and h["capital"] is not None and share > h["capital"]:
            add("✘", t, "份额超持股", f"转让份额 {money(share)} 万元 > 转让方持股 {money(h['capital'])} 万元",
                "份额不能超过转让方认缴出资额；分批转让的按每一笔分别填")
        if h is not None and h["capital"]:
            done = transferred.get(t["from"], D0) + share
            transferred[t["from"]] = done
            if done > h["capital"] and share <= h["capital"]:
                add("⚠", t, "份额超持股", f"累计转让 {money(done)} 万元 > 持股 {money(h['capital'])} 万元",
                    "同一股东多笔转让加起来不能超过持股；核对是否有漏登记的增资")

        share_pct = (share / total_cap * 100) if total_cap else None
        nav_share = (nav * share_pct / 100) if (nav is not None and share_pct is not None) else None
        floor = (nav_share * low_ratio) if nav_share is not None else None
        price_ratio = (price / nav_share * 100) if (price is not None and nav_share) else None

        if price is None:
            add("⚠", t, "价格缺失", f"转让价格认不出：{t['raw_price'] or '（空）'}，税算不出来",
                "补转让价格（万元）；0 元转让就直接写 0，但会被标出来")
        else:
            if price == 0:
                add("✘", t, "0 元转让", "转让价格是 0", "0 元转让没有合理理由，税务会按净资产份额核定；据实填价格")
            elif share is not None and abs(price - share) <= Decimal("0.005"):
                add("⚠", t, "平价转让", f"转让价格 {money(price)} 万元 = 转让份额（平价，按原值）",
                    "平价转让不产生所得，但要看净资产；净资产明显高于原值的容易被核定")
            if floor is not None and price < floor:
                add("✘", t, "低价转让",
                    f"转让价 {money(price)} 万元 < 净资产份额 {money(nav_share)} 万元 × {pct(low_ratio * 100)}"
                    f" = {money(floor)} 万元",
                    "价格明显偏低又无正当理由，税务机关可按净资产份额核定；据实定价或补齐正当理由证明")
        if nav is None:
            add("⚠", t, "缺数", "净资产没填，低价转让判不了", "填转让时点的净资产（万元），或评估值")
        if t["related"]:
            add("⚠", t, "关联方转让", "关联方之间转让", "关联交易价格要能说清合理性，明显偏低会被核定；备好评估报告")
        if h is not None and h["since"] is not None and t["date"] is not None and t["date"] < h["since"]:
            add("✘", t, "日期倒挂", f"转让日期 {t['date']} 早于入股日期 {h['since']}",
                "转让不可能发生在入股之前；核对是不是把入股日期或转让日期填错了")

        stamp = money_y(price * STAMP_RATE) if price is not None else None
        pit = None
        base = None
        origin = None
        kind = h["kind"] if h else "企业"
        if price is not None and kind == "自然人":
            if h is not None and h["paid"] is not None and h["capital"]:
                pr = h["paid"] / h["capital"]
            else:
                pr = Decimal(1)
            origin = money_y(share * pr)
            base = price * 10000 - (origin or D0) - (stamp or D0)
            pit = (base * PIT_RATE).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP) if base > 0 else Decimal("0.00")
        rows.append({"t": t, "holder": h, "kind": kind, "share": share, "price": price,
                     "nav": nav, "share_pct": share_pct, "nav_share": nav_share, "floor": floor,
                     "price_ratio": price_ratio, "stamp": stamp, "origin": origin,
                     "base": base, "pit": pit})
    return rows, issues


def run_all(holders, transfers, low_ratio):
    srows, sissues, tot = analyze_structure(holders)
    trows, tissues = analyze_transfers(holders, transfers, low_ratio)
    return srows, trows, sissues, tissues, tot


def summarize(srows, trows, issues):
    n_bad = sum(1 for p in issues if p["lv"] == "✘")
    n_warn = sum(1 for p in issues if p["lv"] == "⚠")
    tax = sum((r["stamp"] or D0 for r in trows), D0)
    pit = sum((r["pit"] or D0 for r in trows), D0)
    low = sum(1 for p in issues if p["kind"] == "低价转让")
    return {"n_bad": n_bad, "n_warn": n_warn, "stamp": tax, "pit": pit, "low": low}


# ---------- 输出 ----------

def _fill(x):
    from openpyxl.styles import PatternFill
    return PatternFill("solid", fgColor=x)


def _title(ws, text):
    from openpyxl.styles import Font
    ws["A1"] = text
    ws["A1"].font = Font(bold=True, size=12)


def _head(ws, row, n, widths=None):
    from openpyxl.styles import Alignment, Font
    from openpyxl.utils import get_column_letter
    for j in range(1, n + 1):
        c = ws.cell(row, j)
        c.font = Font(bold=True)
        c.fill = _fill("DCE6F1")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    if widths:
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w


LW = {"✘": "F8CBAD", "⚠": "FFF2CC", "·": "F2F2F2"}


def build_structure(path, srows, tot, holders, meta):
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "股东明细"
    head = ["股东", "类型", "出资额(万元)", "实缴(万元)", "实缴比例", "填写持股比例",
            "按出资算比例", "差额(百分点)", "入股日期", "判定"]
    _title(ws, "股权结构表（金额单位：万元）")
    ws.append([])
    ws.append(head)
    _head(ws, 3, len(head), [22, 8, 14, 12, 10, 14, 14, 12, 12, 8])
    for r in srows:
        h = r["h"]
        ws.append([h["name"], h["kind"] or h["kind_raw"] or "未填", float(r["capital"]),
                   float(r["paid"]) if r["paid"] is not None else None,
                   pct(r["paid_ratio"]) if r["paid_ratio"] is not None else "—",
                   pct(h["ratio_fill"]) if h["ratio_fill"] is not None else "—",
                   pct(r["calc"]) if r["calc"] is not None else "—",
                   float(r["diff"]) if r["diff"] is not None else "—",
                   h["since"].isoformat() if h["since"] else "—", r["status"]])
        if r["status"] == "不平":
            ws.cell(ws.max_row, 10).fill = _fill("F8CBAD")
    ws.append(["合计", "", float(tot["total_cap"]), float(tot["total_paid"]),
               "—", pct(tot["sum_fill"]), "100.00%", "—", "—",
               "平" if abs(tot["sum_fill"] - 100) <= PROP_TOL else "不平"])
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("口径说明")
    _title(ws2, "怎么算的")
    lines = [
        "金额单位都是万元；持股比例按百分数（60 表示 60%）；填 0.6 会按 60% 认。",
        "持股比例 = 该股东出资额 ÷ 出资合计 × 100%，与填写的比例差超过 0.01 个百分点就报「比例不平」。",
        "各股东填写比例合计应为 100%，差超过 0.01 个百分点就报「合计非 100%」。",
        "实缴比例 = 实缴 ÷ 出资额，自然人转让个税的「原值」按这个比例折算。",
        "转让份额、转让价格、净资产都用万元；印花税、个税按元显示。",
        DISCLAIM,
    ]
    for i, t in enumerate(lines, 3):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 96
    wb.save(str(path))


def build_transfer(path, trows, meta, low_ratio):
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "转让自查"
    head = ["日期", "转让方", "转让方类型", "受让方", "受让方状态", "转让份额(万元)", "份额比例",
            "净资产(万元)", "净资产份额(万元)", "评估下限(万元)", "转让价格(万元)",
            "价格/净资产份额", "印花税(元)", "原值(元)", "个人所得税(元)", "关联方", "备注"]
    _title(ws, "股权转让自查表（金额单位：万元，税额单位：元）")
    ws.append([])
    ws.append(head)
    _head(ws, 3, len(head), [12, 16, 10, 18, 10, 13, 10, 12, 14, 13, 13, 13, 11, 13, 14, 8, 30])
    for r in trows:
        t = r["t"]
        note = []
        if r["kind"] == "自然人":
            note.append("个税 =（转让价 − 原值 − 印花税）× 20%")
        else:
            note.append("企业转让，并入企业所得税，不单算个税")
        if t["related"]:
            note.append("关联方")
        if r["price"] is not None and r["share"] and abs(r["price"] - r["share"]) <= Decimal("0.005"):
            note.append("平价")
        ws.append([t["date"].isoformat() if t["date"] else "—", t["from"], r["kind"], t["to"],
                   "新增" if (t["to"] not in {x["name"] for x in meta["holders"]} and t["to_new"])
                   else ("名单内" if t["to"] in {x["name"] for x in meta["holders"]} else "名单外"),
                   float(r["share"]), pct(r["share_pct"]) if r["share_pct"] is not None else "—",
                   float(r["nav"]) if r["nav"] is not None else None,
                   float(r["nav_share"]) if r["nav_share"] is not None else "—",
                   float(r["floor"]) if r["floor"] is not None else "—",
                   float(r["price"]) if r["price"] is not None else None,
                   pct(r["price_ratio"]) if r["price_ratio"] is not None else "—",
                   float(r["stamp"]) if r["stamp"] is not None else "—",
                   float(r["origin"]) if r["origin"] is not None else "—",
                   float(r["pit"]) if r["pit"] is not None else "—",
                   "是" if t["related"] else "否", "；".join(note)])
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("汇总")
    _title(ws2, "汇总")
    ws2.append(["项目", "数值"])
    ws2.append(["转让笔数", len(trows)])
    ws2.append(["转让价格合计(万元)", float(sum((r["price"] or D0 for r in trows), D0))])
    ws2.append(["印花税合计(元)", float(sum((r["stamp"] or D0 for r in trows), D0))])
    ws2.append(["自然人个税合计(元)", float(sum((r["pit"] or D0 for r in trows), D0))])
    ws2.append(["低于评估下限笔数", sum(1 for r in trows
                                    if r["floor"] is not None and r["price"] is not None
                                    and r["price"] < r["floor"])])
    ws2.append(["0 元转让笔数", sum(1 for r in trows if r["price"] == 0)])
    ws2.append(["关联方转让笔数", sum(1 for r in trows if r["t"]["related"])])
    _head(ws2, 2, 2, [24, 16])

    ws3 = wb.create_sheet("口径说明")
    _title(ws3, "怎么算的")
    lines = [
        "转让份额、转让价格、净资产按万元；印花税、原值、个税按元。",
        "份额比例 = 转让份额 ÷ 出资合计；净资产份额 = 转让时净资产 × 份额比例。",
        f"评估下限 = 净资产份额 × {pct(low_ratio * 100)}（--low-ratio 可改）；转让价低于它就是低价转让。",
        "印花税 = 转让价格 × 0.05%（万分之五），产权转移书据。",
        "自然人转让个税 =（转让价 − 原值 − 印花税）× 20%；原值 = 转让份额 × 实缴比例（实缴 ÷ 出资额），"
        "实缴没填按全额出资算；算出来是负数的按 0。",
        "企业股东转让并入企业所得税年度汇算，这里不单算。",
        DISCLAIM,
    ]
    for i, t in enumerate(lines, 3):
        ws3.cell(i, 1, t)
    ws3.column_dimensions["A"].width = 100
    wb.save(str(path))


def build_risk(path, issues, srows, trows):
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "风险清单"
    head = ["级别", "对象", "第几行", "问题", "怎么改"]
    _title(ws, "风险清单（✘ 必须改、⚠ 留意、· 看一眼）")
    ws.append([])
    ws.append(head)
    _head(ws, 3, len(head), [8, 26, 9, 62, 60])
    order = {"✘": 0, "⚠": 1, "·": 2}
    for p in sorted(issues, key=lambda x: (order.get(x["lv"], 9), x["row"] or 0)):
        ws.append([p["lv"], p["who"], p["row"] or "—", p["what"], p["fix"]])
        ws.cell(ws.max_row, 1).fill = _fill(LW.get(p["lv"], "FFFFFF"))
    if not issues:
        ws.append(["·", "—", "—", "没有发现问题", "结构和转让两张表都对得上，按申报要求留档"])
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("统计")
    _title(ws2, "统计")
    ws2.append(["项目", "数量"])
    ws2.append(["✘ 必须改", sum(1 for p in issues if p["lv"] == "✘")])
    ws2.append(["⚠ 留意", sum(1 for p in issues if p["lv"] == "⚠")])
    ws2.append(["· 看一眼", sum(1 for p in issues if p["lv"] == "·")])
    kinds = {}
    for p in issues:
        kinds[p["kind"]] = kinds.get(p["kind"], 0) + 1
    for k, v in sorted(kinds.items(), key=lambda x: -x[1]):
        ws2.append([k, v])
    _head(ws2, 2, 2, [22, 10])
    wb.save(str(path))


def cmd_check(a):
    if not (getattr(a, "struct", None) or getattr(a, "transfers", None)):
        return selftest()
    return check_file(a)


def check_file(a):
    low_ratio = parse_low_ratio(a.low_ratio)
    f1 = hk.need_file(a.struct, ".xlsx", ".xlsm", ".csv")
    if not getattr(a, "transfers", None):
        # 只给一张表：认一下是结构表还是转让表，结构表就先做结构体检
        sf, ssheet, holders, scols = load_structure(f1, getattr(a, "sheet", None))
        srows, sissues, tot = analyze_structure(holders)
        print(f"体检：{sf.name}「{ssheet}」{len(holders)} 名股东，出资合计 {money(tot['total_cap'])} 万元，"
              f"实缴合计 {money(tot['total_paid'])} 万元")
        print(f"比例合计：填写 {pct(tot['sum_fill'])}，按出资算 100.00% → "
              + ("平" if abs(tot['sum_fill'] - 100) <= PROP_TOL else "不平"))
        print_issues(srows, [], sissues, [])
        print("\n只给了股权结构表，转让记录没查。把转让记录表当第二个文件再跑一次，出三份表：")
        print(f"  check {f1.name} 转让记录.xlsx")
        return 0

    f2 = hk.need_file(a.transfers, ".xlsx", ".xlsm", ".csv")
    sf, ssheet, holders, scols = load_structure(f1, getattr(a, "sheet", None))
    tf, tsheet, transfers, tcols = load_transfers(f2, getattr(a, "sheet2", None))
    srows, trows, sissues, tissues, tot = run_all(holders, transfers, low_ratio)
    issues = sissues + tissues
    print(f"体检：{sf.name}「{ssheet}」{len(holders)} 名股东，出资合计 {money(tot['total_cap'])} 万元，"
          f"实缴合计 {money(tot['total_paid'])} 万元")
    print(f"      {tf.name}「{tsheet}」{len(transfers)} 笔转让")
    print(f"比例合计：填写 {pct(tot['sum_fill'])}，按出资算 100.00% → "
          + ("平" if abs(tot['sum_fill'] - 100) <= PROP_TOL else "不平"))
    print_issues(srows, trows, sissues, tissues)

    out_dir = Path(a.out_dir).expanduser() if getattr(a, "out_dir", None) else Path.cwd()
    x1 = hk.new_path(out_dir / "股权结构表.xlsx")
    x2 = hk.new_path(out_dir / "转让自查表.xlsx")
    x3 = hk.new_path(out_dir / "风险清单.xlsx")
    meta = {"holders": holders, "file": sf.name, "sheet": ssheet}
    build_structure(x1, srows, tot, holders, meta)
    build_transfer(x2, trows, meta, low_ratio)
    build_risk(x3, issues, srows, trows)

    print("\n已生成：")
    print(f"  {x1}")
    print("    股东明细（出资、实缴、填写比例 vs 计算比例、判定）+ 口径说明")
    print(f"  {x2}")
    print("    转让自查（份额比例、净资产份额、评估下限、印花税、原值、个税、关联方）+ 汇总 + 口径说明")
    print(f"  {x3}")
    print("    风险清单（✘ 必须改、⚠ 留意、· 看一眼）+ 统计")
    print("\n" + DISCLAIM)
    return 0


def print_issues(srows, trows, sissues, tissues):
    issues = sissues + tissues
    if not issues:
        if trows or tissues:
            print("\n没有发现问题：比例对得上、转让份额没超、价格都在评估下限以上。")
        else:
            print("\n股权结构没发现问题：出资、比例和合计都对得上。")
        return
    lv_name = {"✘": "必须改", "⚠": "留意", "·": "看一眼"}
    print(f"\n问题 {len(issues)} 条：")
    for lv in ("✘", "⚠", "·"):
        lst = [p for p in issues if p["lv"] == lv]
        if not lst:
            continue
        print(f"\n{lv} {lv_name[lv]}（{len(lst)} 条）")
        for p in lst:
            where = f"第 {p['row']} 行" if p["row"] else "结构表"
            print(f"  · {where} {p['who']}：{p['what']}")
            print(f"    怎么改：{p['fix']}")
    s = summarize(srows, trows, issues)
    print(f"\n合计：印花税 {money(s['stamp'])} 元，自然人个税 {money(s['pit'])} 元，"
          f"低价转让 {s['low']} 笔。")
    print("改完重跑 check 复核；结构和转让都平了再做申报或工商变更。")


def parse_low_ratio(s):
    try:
        x = Decimal(str(s))
    except (InvalidOperation, ValueError):
        raise hk.UserError(f"--low-ratio 要写数字（比如 0.7 或 70）：{s}")
    if x > 1:
        x = x / 100
    if not (0 < x <= 1):
        raise hk.UserError(f"--low-ratio 要在 0–1 之间（或写 70 表示 70%）：{s}")
    return x


# ---------- 自检 ----------

def selftest():
    print("内置例子自检（股权结构与转让自查）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    D = Decimal

    def H(name, kind, cap, ratio, paid, since, row=4):
        return {"row": row, "name": name, "kind_raw": kind, "kind": kind,
                "capital": D(str(cap)), "ratio_fill": D(str(ratio)),
                "paid": D(str(paid)), "since": since, "raw_ratio": str(ratio)}

    def T(dt, frm, to, share, price, nav, related=None, new=False, row=4):
        return {"row": row, "date": dt, "raw_date": dt.isoformat() if dt else "",
                "from": frm, "to": to, "share": D(str(share)) if share is not None else None,
                "price": D(str(price)) if price is not None else None,
                "nav": D(str(nav)) if nav is not None else None,
                "related": related, "to_new": new,
                "raw_share": str(share or ""), "raw_price": str(price or "")}

    holders = [H("张伟", "自然人", 60, 60, 60, date(2019, 3, 15), 4),
               H("华信投资", "企业", 30, 30, 30, date(2020, 6, 1), 5),
               H("李娜", "自然人", 10, 10, 5, date(2025, 9, 10), 6)]

    print("\n例子 1：三家股东，出资 60/30/10，比例 60%/30%/10%")
    srows, sissues, tot = analyze_structure(holders)
    ok(tot["total_cap"] == D("100"), "出资合计 = 60 + 30 + 10 = 100 万元")
    ok(tot["total_paid"] == D("95"), f"实缴合计 = 60 + 30 + 5 = {money(tot['total_paid'])}（应 95）")
    ok(srows[0]["calc"] == D("60") and srows[1]["calc"] == D("30") and srows[2]["calc"] == D("10"),
       "按出资算比例分别是 60%、30%、10%")
    ok(all(r["status"] == "合理" for r in srows), "三行比例都与出资对得上")
    ok(abs(tot["sum_fill"] - 100) <= PROP_TOL, "填写比例合计 100% → 平")
    ok(srows[2]["paid_ratio"] == D("50"), f"李娜实缴比例 = 5 ÷ 10 = {pct(srows[2]['paid_ratio'])}（应 50%）")

    print("\n例子 2：比例填错、合计不是 100%")
    bad = [H("张伟", "自然人", 60, 66.67, 60, date(2019, 3, 15), 4),
           H("华信投资", "企业", 30, 30, 30, date(2020, 6, 1), 5),
           H("李娜", "自然人", 10, 10, 5, date(2025, 9, 10), 6)]
    srows2, sissues2, tot2 = analyze_structure(bad)
    ok(srows2[0]["status"] == "不平" and abs(srows2[0]["diff"] - D("6.67")) <= D("0.001"),
       f"填写 66.67%、按出资 60% → 差 6.67 个百分点（实际 {pct(srows2[0]['diff'])}）")
    ok(any(p["kind"] == "比例不平" for p in sissues2), "check 报出「比例不平」")
    ok(abs(tot2["sum_fill"] - D("106.67")) <= D("0.001"), "填写合计 106.67%")
    ok(any(p["kind"] == "合计非 100%" for p in sissues2), "check 报出「合计非 100%」")

    print("\n例子 3：出资为负、比例为负、同名股东")
    neg = [H("张伟", "自然人", -6, -10, 10, date(2020, 1, 1), 4),
           H("张伟", "企业", 30, 100, 30, date(2020, 1, 1), 5)]
    _, neg_issues, _ = analyze_structure(neg)
    kinds = [p["kind"] for p in neg_issues]
    ok("出资为负" in kinds, "出资 −6 → 报「出资为负」")
    ok("比例为负" in kinds, "比例 −10 → 报「比例为负」")
    ok("同名股东" in kinds, "股东「张伟」出现两次 → 报「同名股东」")
    ok(any(p["kind"] == "合计非 100%" for p in neg_issues), "负出资把合计算歪 → 报「合计非 100%」")

    print("\n例子 4：一笔正常转让（张伟 → 王强，10 万份，30 万价，净资产 300 万）")
    tr = [T(date(2026, 3, 1), "张伟", "王强（新增）", 10, 30, 300, False, True, 4)]
    trows, tissues, = analyze_transfers(holders, tr, D("0.7"))
    r = trows[0]
    ok(r["share_pct"] == D("10"), f"份额比例 = 10 ÷ 100 = {pct(r['share_pct'])}")
    ok(r["nav_share"] == D("30"), f"净资产份额 = 300 × 10% = {money(r['nav_share'])} 万元")
    ok(r["floor"] == D("21"), f"评估下限 = 30 × 70% = {money(r['floor'])} 万元")
    ok(r["price_ratio"] == D("100"), f"价格/净资产份额 = 30 ÷ 30 = {pct(r['price_ratio'])}")
    ok(r["stamp"] == D("150.00"), f"印花税 = 30 万 × 0.05% = {money(r['stamp'])} 元（应 150）")
    ok(r["origin"] == D("100000.00"), f"原值 = 10 万 × 100%（实缴 60/60）= {money(r['origin'])} 元")
    ok(r["pit"] == D("39970.00"),
       f"个税 =（300000 − 100000 − 150）× 20% = {money(r['pit'])} 元（应 39970）")
    ok(not any(p["kind"] in ("低价转让", "0 元转让", "平价转让") for p in tissues), "这笔不报低价、不平价")

    print("\n例子 5：低价转让（企业股东 30 万份，20 万价，净资产 300 万）")
    tr5 = [T(date(2026, 4, 10), "华信投资", "赵敏（新增）", 30, 20, 300, False, True, 8)]
    trows5, tis5, = analyze_transfers(holders, tr5, D("0.7"))
    r5 = trows5[0]
    ok(r5["nav_share"] == D("90") and r5["floor"] == D("63"),
       f"净资产份额 90 万，下限 63 万；转让价 20 万 → 低价")
    ok(any(p["kind"] == "低价转让" and p["lv"] == "✘" for p in tis5), "check 报出「低价转让」")
    ok(r5["pit"] is None, "企业股东不单算个税")

    print("\n例子 6：0 元转让、平价转让、关联方、份额超持股")
    tr6 = [T(date(2026, 5, 1), "李娜", "张伟", 5, 0, 300, False, False, 9),
           T(date(2026, 5, 2), "李娜", "张伟", 2, 2, 300, False, False, 10),
           T(date(2026, 5, 3), "张伟", "李娜", 1, 5, 300, True, False, 11),
           T(date(2026, 5, 4), "李娜", "张伟", 20, 30, 300, False, False, 12)]
    trows6, tis6 = analyze_transfers(holders, tr6, D("0.7"))
    kinds6 = [p["kind"] for p in tis6]
    ok("0 元转让" in kinds6, "价格 0 → 报「0 元转让」")
    ok("平价转让" in kinds6, "价格 = 份额（2 万）→ 报「平价转让」")
    ok("关联方转让" in kinds6, "关联方 → 报「关联方转让」")
    ok("份额超持股" in kinds6, "李娜持股 10 万、转 20 万 → 报「份额超持股」")
    ok(trows6[1]["pit"] == D("1998.00"),
       f"平价转让 2 万，原值 1 万（实缴 50%），印花税 10 元 → 所得 9990 × 20% = {money(trows6[1]['pit'])}"
       f"（应 1998.00，平价不等于不缴税）")

    print("\n例子 7：日期倒挂、受让方不在名单、价格缺失")
    tr7 = [T(date(2025, 1, 5), "李娜", "王强（新增）", 1, 3, 300, False, True, 9),
           T(date(2026, 6, 1), "张伟", "刘洋", 1, 3, 300, False, False, 10),
           T(date(2026, 6, 2), "张伟", "王强（新增）", 1, None, 300, False, True, 11)]
    _, tis7 = analyze_transfers(holders, tr7, D("0.7"))
    kinds7 = [p["kind"] for p in tis7]
    ok("日期倒挂" in kinds7, "转让日 2025-01-05 早于李娜入股 2025-09-10 → 报「日期倒挂」")
    ok("受让方不在名单" in kinds7, "刘洋不在股东名单、没标新增 → 报「受让方不在名单」")
    ok("价格缺失" in kinds7, "价格空着 → 报「价格缺失」")

    print("\n例子 8：--low-ratio 可改")
    tr8 = [T(date(2026, 3, 1), "张伟", "王强（新增）", 10, 18, 300, False, True, 4)]
    _, tis8a = analyze_transfers(holders, tr8, D("0.7"))
    _, tis8b = analyze_transfers(holders, tr8, D("0.5"))
    ok(any(p["kind"] == "低价转让" for p in tis8a), "下限 70%（21 万）时，18 万 → 低价转让")
    ok(not any(p["kind"] == "低价转让" for p in tis8b), "下限降到 50%（15 万）时，18 万不算低价")
    ok(parse_low_ratio("0.7") == D("0.7") and parse_low_ratio("70") == D("0.7"),
       "--low-ratio 0.7 和 70 都按 70%")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：比例核对、合计 100%、份额超持股、低价/平价/0 元、关联方、日期倒挂、"
          "印花税、原值、个税都算得对。")
    return 0


# ---------- sample ----------

def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font
    from openpyxl.utils import get_column_letter

    out = Path(a.out).expanduser() if a.out else Path.cwd()
    if out.suffix.lower() == ".xlsx":
        out = out.parent
    out.mkdir(parents=True, exist_ok=True)
    p1 = hk.new_path(out / "股权结构.xlsx")
    p2 = hk.new_path(out / "转让记录.xlsx")

    wb = Workbook()
    ws = wb.active
    ws.title = "股东"
    ws["A1"] = "股权结构表（示例，人名、公司名都是编的；金额单位万元）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["股东", "类型", "出资额", "持股比例", "实缴", "入股日期"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = _fill("DCE6F1")
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    rows = [("张伟", "自然人", 60, "60%", 60, date(2019, 3, 15)),
            ("华信投资有限公司", "企业", 30, "30%", 30, date(2020, 6, 1)),
            ("李娜", "自然人", 10, "10%", 5, date(2025, 9, 10))]
    for i, r in enumerate(rows, 4):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j == 6:
                c.number_format = "yyyy-mm-dd"
    for j, w in enumerate([22, 10, 14, 12, 10, 14], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("说明")
    ws2["A1"] = "这份示例的看点"
    ws2["A1"].font = Font(bold=True, size=12)
    lines = [
        "出资 60 + 30 + 10 = 100 万元，比例 60% + 30% + 10% = 100%，合计是平的。",
        "李娜实缴 10 万里只缴了 5 万，实缴比例 50%，自然人转让个税的原值按这个比例折算。",
        "李娜入股日期 2025-09-10，转让记录里有一笔 2025-01-05 的转让，故意做成日期倒挂。",
    ]
    for i, t in enumerate(lines, 3):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 90
    wb.save(str(p1))

    wb2 = Workbook()
    wt = wb2.active
    wt.title = "转让记录"
    wt["A1"] = "转让记录表（示例；金额单位万元）"
    wt["A1"].font = Font(bold=True, size=12)
    head2 = ["日期", "转让方", "受让方", "转让份额", "转让价格", "净资产", "是否关联方"]
    for j, h in enumerate(head2, 1):
        c = wt.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = _fill("DCE6F1")
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    trs = [
        (date(2026, 3, 1), "张伟", "王强（新增）", 10, 30, 300, "否"),
        (date(2026, 4, 10), "华信投资有限公司", "赵敏（新增）", 30, 20, 300, "否"),
        (date(2026, 5, 20), "李娜", "张伟", 5, 5, 300, "否"),
        (date(2026, 6, 15), "张伟", "华信投资有限公司", 2, 0, 300, "否"),
        (date(2026, 7, 1), "张伟", "李娜", 1, 5, 300, "是"),
        (date(2026, 8, 1), "张伟", "王强（新增）", 25, 90, 300, "否"),
        (date(2026, 9, 1), "张伟", "刘洋", 1, 4, 300, "否"),
        (date(2026, 10, 1), "李娜", "王强（新增）", 20, 30, 300, "否"),
        (date(2025, 1, 5), "李娜", "王强（新增）", 1, 3, 300, "否"),
    ]
    for i, r in enumerate(trs, 4):
        for j, v in enumerate(r, 1):
            c = wt.cell(i, j, v)
            if j == 1:
                c.number_format = "yyyy-mm-dd"
    for j, w in enumerate([12, 18, 18, 12, 12, 10, 11], 1):
        wt.column_dimensions[get_column_letter(j)].width = w
    wt.freeze_panes = "A4"

    wt2 = wb2.create_sheet("说明")
    wt2["A1"] = "故意留的问题"
    wt2["A1"].font = Font(bold=True, size=12)
    lines2 = [
        "第 1 笔：张伟转 10 万份、30 万价，净资产份额 30 万，价格公道，正常。",
        "第 2 笔：企业股东转 30 万份、20 万价，低于净资产份额 90 万的 70%（63 万）→ 低价转让。",
        "第 3 笔：李娜转 5 万份、5 万价 → 平价（价格 = 份额），5 万也低于下限 10.5 万，低价 + 平价两条都报。",
        "第 4 笔：张伟转 2 万份、0 元 → 0 元转让。",
        "第 5 笔：转给李娜、标了关联方 → 关联方转让。",
        "第 6 笔：转 25 万份、90 万价，价格够，正常。",
        "第 7 笔：受让方刘洋不在股东名单、也没标新增 → 受让方不在名单。",
        "第 8 笔：李娜只持 10 万份，却转 20 万份 → 份额超持股。",
        "第 9 笔：2025-01-05 早于李娜入股 2025-09-10 → 日期倒挂。",
        "跑 check 股权结构.xlsx 转让记录.xlsx 看风险清单。",
    ]
    for i, t in enumerate(lines2, 3):
        wt2.cell(i, 1, t)
    wt2.column_dimensions["A"].width = 92
    wb2.save(str(p2))

    print(f"已存：{p1}（股东 3 名 + 说明）")
    print(f"已存：{p2}（转让 9 笔 + 说明）")
    print("故意留的：低价转让 4 笔（含 0 元那笔）、0 元 1 笔、平价 1 笔、关联方 1 笔、"
          "受让方不在名单 1 笔、份额超持股 1 笔、日期倒挂 1 笔、累计转让超持股 1 笔。")
    print("\n接着跑：check 股权结构.xlsx 转让记录.xlsx　（出风险清单前的体检）")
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
    p = argparse.ArgumentParser(prog="guquan.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("check", help="不带文件=内置例子自检；带文件=体检股权结构和转让记录")
    c.add_argument("struct", nargs="?", help="股权结构表（不给就跑内置自检）")
    c.add_argument("transfers", nargs="?", help="转让记录表（和股权结构表一起给）")
    c.add_argument("--sheet", help="股权结构表在 Excel 的第几张表")
    c.add_argument("--sheet2", help="转让记录表在 Excel 的第几张表")
    c.add_argument("--low-ratio", default="0.7", help="低价转让下限，净资产份额的几成，默认 0.7（写 70 也认）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("sample", help="造示例：股权结构 3 名股东、转让记录 9 笔（含各种问题）")
    c.add_argument("--out", help="存到哪个目录")
    return hk.run(p, {"check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
