"""外贸单证一致性核对：读一张单证对照表（单证类型、单证号、日期、品名、数量、单价、金额、毛重、净重、
件数、收货人、起运港、目的港），逐张自检金额 = 数量 × 单价、数量 / 金额为正，跨单证核对
发票↔装箱单（数量、毛重、净重、件数）、发票↔提单（件数、毛重）、报关单↔发票金额、合同↔发票金额、
品名（去空格全半角）、收货人、目的港和日期顺序，查单证号重复、类型不认识、缺关键字段。
出单证核对表、差异清单、汇总三份 Excel。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

TOL = Decimal("0.01")          # 金额 = 数量 × 单价 的绝对容差（元）
AMOUNT_TOL = Decimal("0.01")   # 跨单证金额比的相对容差（1%）
WEIGHT_TOL = Decimal("0.01")   # 毛重、净重的绝对容差（kg）

TYPES = ("商业发票", "装箱单", "提单", "报关单", "合同")

TYPE_ALIASES = {
    "商业发票": ("商业发票", "发票", "出口发票", "销售发票", "商业发票commercialinvoice",
                 "commercialinvoice", "invoice", "inv"),
    "装箱单": ("装箱单", "箱单", "包装单", "装箱明细", "装箱清单", "packinglist", "pl"),
    "提单": ("提单", "海运提单", "正本提单", "已装船提单", "billoflading", "bl", "bol"),
    "报关单": ("报关单", "出口报关单", "海关报关单", "报关单据", "declaration",
               "customsdeclaration", "customs"),
    "合同": ("合同", "销售合同", "外销合同", "外贸合同", "出口合同", "购销合同", "contract", "salecontract"),
}

# 每类单证缺了就算缺关键字段的列
REQUIRED = {
    "商业发票": ("dno", "date", "name", "qty", "price", "amount", "consignee", "pod"),
    "装箱单": ("dno", "date", "name", "qty", "gross", "net", "pkgs"),
    "提单": ("dno", "date", "name", "pkgs", "gross", "consignee", "pol", "pod"),
    "报关单": ("dno", "date", "name", "qty", "amount"),
    "合同": ("dno", "date", "name", "amount", "consignee"),
}

# ---------- 表头 ----------

ALIASES = {
    "dtype": ("单证类型", "单据类型", "单证种类", "单据种类", "证别", "单证名称", "类型"),
    "dno": ("单证号", "单证编号", "单据号", "单据编号", "单号", "号码", "编号",
            "发票号", "提单号", "合同号", "报关单号"),
    "date": ("日期", "单证日期", "出单日期", "签发日期", "开船日期", "申报日期", "合同日期", "制单日期"),
    "name": ("品名", "货物名称", "商品名称", "品名规格", "货物", "商品", "名称及规格", "货名"),
    "qty": ("数量", "总数量", "成交数量", "数量合计"),
    "price": ("单价", "成交单价", "价格"),
    "amount": ("金额", "总金额", "总价", "货值", "成交金额", "发票金额", "价款", "金额合计"),
    "gross": ("毛重kg", "毛重", "总毛重", "毛重千克"),
    "net": ("净重kg", "净重", "总净重", "净重千克"),
    "pkgs": ("件数", "箱数", "包装件数", "总件数", "总箱数", "包数"),
    "consignee": ("收货人", "收货方", "买方", "进口商", "收货单位", "客户名称", "收货人名称"),
    "pol": ("起运港", "装运港", "发货港", "起运地", "起运口岸", "装货港"),
    "pod": ("目的港", "卸货港", "到达港", "目的地", "目的口岸", "卸货口岸"),
    "note": ("备注", "说明", "备注说明", "情况说明"),
}
ORDER = ["dtype", "dno", "date", "name", "qty", "price", "amount", "gross", "net",
         "pkgs", "consignee", "pol", "pod", "note"]
CNAME = {"dtype": "单证类型", "dno": "单证号", "date": "日期", "name": "品名", "qty": "数量",
         "price": "单价", "amount": "金额", "gross": "毛重kg", "net": "净重kg", "pkgs": "件数",
         "consignee": "收货人", "pol": "起运港", "pod": "目的港", "note": "备注"}

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
EXCEL_EPOCH = date(1899, 12, 30)
NUM_STRIP = re.compile(r"[^0-9.\-+]")
PUNCT = re.compile(r"[\s　\-_/／·．.．、,，;；:：()（）\[\]【】]")

DISCLAIM = ("单证核对只按对照表里的字段比：金额、数量、重量、件数按数值比，品名去空格、全半角、"
            "分隔符后比，收货人和目的港按文本比；单据本身的法律效力以正本为准。")


# ---------- 归一化 ----------

def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"\s+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def key(s):
    """值比对用：全半角归一、去空格、去标点、转小写。"""
    t = unicodedata.normalize("NFKC", str(s or ""))
    t = PUNCT.sub("", t)
    return t.lower()


def items(s):
    """品名拆成集合：一个格子写多个品名时用顿号、逗号、斜杠、分号或换行分隔。"""
    t = unicodedata.normalize("NFKC", str(s or ""))
    out = set()
    for part in re.split(r"[、,，/／;；|\n]+", t):
        k = PUNCT.sub("", part).lower()
        if k:
            out.add(k)
    return out


def canon_type(v):
    t = unicodedata.normalize("NFKC", str(v or ""))
    k = PUNCT.sub("", t).lower()
    if not k:
        return None
    for name, als in TYPE_ALIASES.items():
        for a in als:
            if k == key(a):
                return name
    for name, als in TYPE_ALIASES.items():
        for a in als:
            if key(a) and key(a) in k:
                return name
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


def score_doc(cols):
    if "dtype" not in cols or "dno" not in cols:
        return -1
    n = len(cols)
    if "amount" in cols or "qty" in cols:
        n += 2
    if "name" in cols:
        n += 1
    return n


def find_header(rows):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, ALIASES, ORDER)
        sc = score_doc(cols)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2], best[0]


# ---------- 日期、数字 ----------

def parse_date(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, (int, float)):
        x = int(v)
        if 19000101 <= x <= 21001231:
            try:
                return date(x // 10000, x // 100 % 100, x % 100)
            except ValueError:
                return None
        if 20000 <= x <= 80000:
            return EXCEL_EPOCH + timedelta(days=x)
        return None
    m = DATE_RE.search(str(v).strip())
    if not m:
        return None
    try:
        if m.group("y4"):
            return date(int(m.group("y4")), int(m.group("m4")), int(m.group("d4")))
        return date(int(m.group("y8")), int(m.group("m8")), int(m.group("d8")))
    except ValueError:
        return None


def parse_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, int):
        return Decimal(v)
    if isinstance(v, float):
        if v != v or v in (float("inf"), float("-inf")):
            return None
        return Decimal(str(v))
    s = str(v).strip()
    if not s:
        return None
    s2 = NUM_STRIP.sub("", s)
    if not s2 or s2 in ("-", "+", ".", "-.", "+."):
        return None
    try:
        return Decimal(s2)
    except InvalidOperation:
        return None


def q(x):
    return (x if isinstance(x, Decimal) else Decimal(str(x))).quantize(Decimal("0.01"), ROUND_HALF_UP)


def money(x):
    return "—" if x is None else f"{x:,.2f}"


def qty_s(x):
    if x is None:
        return "—"
    if x == x.to_integral_value():
        return f"{int(x):,}"
    return f"{x.normalize():,}"


def pct(x):
    return "—" if x is None else f"{x * 100:.2f}%"


def fmt_d(d):
    return "" if d is None else d.isoformat()


# ---------- 解析 ----------

def parse_docs(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        raw_type = str(g("dtype") or "").strip()
        if raw_type.startswith(("合计", "小计", "总计", "本页合计", "注：", "说明")):
            continue
        dno = str(g("dno") or "").strip()
        if not raw_type and not dno:
            continue
        out.append({
            "row": i + 1,
            "raw_type": raw_type,
            "type": canon_type(raw_type),
            "dno": dno,
            "date": parse_date(g("date")),
            "name": str(g("name") or "").strip(),
            "qty": parse_num(g("qty")),
            "price": parse_num(g("price")),
            "amount": parse_num(g("amount")),
            "gross": parse_num(g("gross")),
            "net": parse_num(g("net")),
            "pkgs": parse_num(g("pkgs")),
            "consignee": str(g("consignee") or "").strip(),
            "pol": str(g("pol") or "").strip(),
            "pod": str(g("pod") or "").strip(),
            "note": str(g("note") or "").strip(),
            "raw_date": str(g("date") or "").strip(),
        })
    return out


def label(d):
    if d is None:
        return "—"
    t = d["type"] or d["raw_type"] or "单证"
    if d["dno"]:
        return f"{t} {d['dno']}"
    return f"{t}（第 {d['row']} 行）"


# ---------- 核对 ----------

def diff_text(a, b, unit="", pct_base=None, whole=False):
    if a is None or b is None:
        return "—"
    dv = a - b
    s = (f"{int(dv):+,}{unit}" if whole and dv == dv.to_integral_value()
         else f"{dv:+,.2f}{unit}")
    if pct_base not in (None, 0):
        s += f"（{dv / pct_base * 100:+.2f}%）"
    return s


def first_val(docs, field):
    for d in docs:
        if d.get(field):
            return d[field]
    return None


def analyze(docs, tol, atol):
    issues = []
    checks = []

    def issue(lv, row, who, what, fix):
        issues.append({"lv": lv, "row": row, "who": who, "what": what, "fix": fix})

    def chk(point, an, av, bn, bv, diff, verdict):
        checks.append({"point": point, "a_name": an, "a_val": av,
                       "b_name": bn, "b_val": bv, "diff": diff, "verdict": verdict})

    # 1. 单证本身：类型、单证号、日期、关键字段
    good, seen, dup = [], {}, []
    for d in docs:
        if d["type"] is None:
            issue("✘", d["row"], d["raw_type"] or "（空）",
                  f"单证类型认不出：{d['raw_type'] or '（空）'}",
                  "只能写商业发票、装箱单、提单、报关单、合同五种；"
                  "写发票、箱单、B/L、报关、合同的简称也认，其他类型这张表不核对")
            d["status"] = "类型不认识"
            continue
        if not d["dno"]:
            issue("✘", d["row"], d["type"], "缺单证号",
                  "补上单证号：跨单证核对、查重复都靠它，不能空着")
            d["status"] = "缺单证号"
            good.append(d)
            continue
        k = (d["type"], key(d["dno"]))
        if k in seen:
            first = seen[k]
            dup.append(d)
            d["status"] = "单证号重复"
            issue("✘", d["row"], label(d),
                  f"单证号和第 {first['row']} 行重复（同一个单证号出现两次）",
                  "同一张单证只填一行（多行商品合成一行写合计）；确实是两张不同单证就换号")
            continue
        seen[k] = d
        d["status"] = "正常"
        good.append(d)

    # 同一个号被两种单证用了
    by_no = {}
    for d in good:
        by_no.setdefault(key(d["dno"]), []).append(d)
    for no, ds in by_no.items():
        types = sorted({x["type"] for x in ds})
        if len(types) > 1:
            issue("⚠", ds[-1]["row"], f"单证号 {ds[-1]['dno']}",
                  f"同一个单证号「{ds[-1]['dno']}」被 {'、'.join(types)} 共用",
                  "不同单证的编号体系不一样，撞号多半是抄错；核对后改成各自的号")

    for d in good:
        if d["date"] is None:
            issue("✘", d["row"], label(d), f"日期认不出：{d['raw_date'] or '（空）'}",
                  "改成 2026-11-25、2026/11/25、2026年11月25日、20261125 或 Excel 日期；日期顺序要核对")
        for role in REQUIRED[d["type"]]:
            if d.get(role) in (None, ""):
                lv = "✘" if role in ("date",) else "⚠"
                issue(lv, d["row"], label(d), f"缺{CNAME[role]}",
                      f"{d['type']}的关键字段：{CNAME[role]}；缺了这项，相关核对只能跳过")
        if d["gross"] is not None and d["net"] is not None and d["gross"] < d["net"]:
            issue("⚠", d["row"], label(d), f"毛重 {money(d['gross'])} 小于净重 {money(d['net'])}",
                  "毛重包含包装，一定大于净重；两个数写反了或者其中一个填错")

    # 2. 每张单证自检
    for d in good:
        who = label(d)
        if d["qty"] is not None and d["price"] is not None and d["amount"] is not None:
            calc = d["qty"] * d["price"]
            dv = abs(d["amount"] - calc)
            if dv <= tol:
                chk("金额 = 数量 × 单价", who, money(d["amount"]), "计算值",
                    f"{qty_s(d['qty'])} × {money(d['price'])} = {money(calc)}",
                    diff_text(d["amount"], calc), "通过")
            else:
                chk("金额 = 数量 × 单价", who, money(d["amount"]), "计算值",
                    f"{qty_s(d['qty'])} × {money(d['price'])} = {money(calc)}",
                    diff_text(d["amount"], calc), "差异")
                issue("✘", d["row"], who,
                      f"金额 {money(d['amount'])} ≠ 数量 × 单价 = {money(calc)}（差 {money(dv)}）",
                      f"三选一改：金额改成 {money(calc)}、单价改成 {money(q(d['amount'] / d['qty']))}，"
                      "或数量改对；容差是 " + money(tol) + "，超了就是硬伤")
        if d["qty"] is not None:
            ok = d["qty"] > 0
            chk("数量为正", who, qty_s(d["qty"]), "应 > 0", "—", "—" if ok else "数量不是正数",
                "通过" if ok else "差异")
            if not ok:
                issue("✘", d["row"], who, f"数量是 {qty_s(d['qty'])}，不是正数",
                      "数量写正数；退货、冲销用备注说明，别用负数")
        if d["amount"] is not None:
            ok = d["amount"] > 0
            chk("金额为正", who, money(d["amount"]), "应 > 0", "—", "—" if ok else "金额不是正数",
                "通过" if ok else "差异")
            if not ok:
                issue("✘", d["row"], who, f"金额是 {money(d['amount'])}，不是正数",
                      "金额写正数；折扣、佣金在备注说明，别用负数冲")
        if d["pkgs"] is not None:
            ok = d["pkgs"] > 0
            chk("件数为正", who, qty_s(d["pkgs"]), "应 > 0", "—", "—" if ok else "件数不是正数",
                "通过" if ok else "差异")
            if not ok:
                issue("✘", d["row"], who, f"件数是 {qty_s(d['pkgs'])}，不是正数",
                      "件数写正整数；拼箱的写实际件数")
        if d["gross"] is not None and d["net"] is not None:
            ok = d["gross"] >= d["net"]
            chk("毛重 ≥ 净重", who, money(d["gross"]), "净重", money(d["net"]),
                diff_text(d["gross"], d["net"], " kg"), "通过" if ok else "差异")
            if not ok:
                issue("⚠", d["row"], who, "毛重小于净重", "两个数写反了，或其中一个是错的")

    # 3. 按类型汇总（一类多张就合计）
    agg = {}
    for d in good:
        a = agg.setdefault(d["type"], {"docs": [], "qty": None, "amount": None, "gross": None,
                                       "net": None, "pkgs": None, "names": set()})
        a["docs"].append(d)
        for f in ("qty", "amount", "gross", "net", "pkgs"):
            if d[f] is not None:
                a[f] = (a[f] or Decimal(0)) + d[f]
        a["names"] |= items(d["name"])
    for t, a in agg.items():
        a["consignee"] = first_val(a["docs"], "consignee")
        a["pod"] = first_val(a["docs"], "pod")
        a["pol"] = first_val(a["docs"], "pol")
        a["date"] = min((d["date"] for d in a["docs"] if d["date"]), default=None)
        for f, cn in (("consignee", "收货人"), ("pod", "目的港")):
            vals = {key(d[f]) for d in a["docs"] if d[f]}
            if len(vals) > 1:
                issue("⚠", a["docs"][-1]["row"], t,
                      f"同类单证里{cn}不一致：{'、'.join(sorted(d[f] for d in a['docs'] if d[f]))}",
                      f"统一{cn}；跨单证核对按第一张的写")
        a["date_max"] = max((d["date"] for d in a["docs"] if d["date"]), default=None)

    def a_name(t):
        a = agg.get(t)
        if not a:
            return t
        if len(a["docs"]) == 1:
            return label(a["docs"][0])
        return f"{t}（{len(a['docs'])} 张合计）"

    def side(t):
        """返回 (单证名, 汇总)；没有这类单证就返回 (类型名, None)"""
        return (a_name(t), agg.get(t)) if t in agg else (t, None)

    def miss(t, what):
        issue("⚠", None, t, f"表里没有{t}，{what}没核对",
              f"补上{t}那一行；确实没有这张单证（比如空运没有提单）就在备注说明，这项跳过")

    # 数量、重量、件数
    for f, cn, t1, t2 in (
            ("qty", "数量", "商业发票", "装箱单"),
            ("gross", "毛重", "商业发票", "装箱单"),
            ("net", "净重", "商业发票", "装箱单"),
            ("pkgs", "件数", "商业发票", "装箱单"),
            ("pkgs", "件数", "商业发票", "提单"),
            ("gross", "毛重", "商业发票", "提单")):
        n1, a1 = side(t1)
        n2, a2 = side(t2)
        point = f"{t1}↔{t2} {cn}"
        if a1 is None:
            miss(t1, f"{t1}↔{t2}的{cn}")
            chk(point, n1, "—", n2, "—", "—", "未核对")
            continue
        if a2 is None:
            miss(t2, f"{t1}↔{t2}的{cn}")
            chk(point, n1, "—", n2, "—", "—", "未核对")
            continue
        v1, v2 = a1[f], a2[f]
        if v1 is None or v2 is None:
            lack = t1 if v1 is None else t2
            issue("⚠", None, f"{t1}↔{t2}",
                  f"{lack}没填{cn}，这一项没核对", f"在{lack}那一行补上{cn}")
            chk(point, n1, money(v1) if f != "qty" and f != "pkgs" else qty_s(v1),
                n2, money(v2) if f != "qty" and f != "pkgs" else qty_s(v2), "—", "未核对")
            continue
        tol_f = WEIGHT_TOL if f in ("gross", "net") else Decimal(0)
        unit = " kg" if f in ("gross", "net") else ""
        dv = abs(v1 - v2)
        if dv <= tol_f:
            chk(point, n1, money(v1) if unit else qty_s(v1), n2,
                money(v2) if unit else qty_s(v2), diff_text(v1, v2, unit, whole=not unit), "通过")
        else:
            chk(point, n1, money(v1) if unit else qty_s(v1), n2,
                money(v2) if unit else qty_s(v2), diff_text(v1, v2, unit, whole=not unit), "差异")
            issue("✘", a2["docs"][0]["row"] if a2["docs"] else None, f"{t1}↔{t2}",
                  f"{cn}对不上：{t1} {qty_s(v1) if not unit else money(v1)}，"
                  f"{t2} {qty_s(v2) if not unit else money(v2)}（差 {qty_s(dv) if not unit else money(dv)}{' kg' if unit else ''}）",
                  f"以实际装运为准改一致的数；改哪一个先看报关和提单——提单是承运人签的，最难改")

    # 金额（按比例容差）
    for t in ("报关单", "合同"):
        n1, a1 = side("商业发票")
        n2, a2 = side(t)
        point = f"{t}↔商业发票 金额"
        if a1 is None or a2 is None or a1["amount"] is None or a2["amount"] is None:
            lack = "商业发票" if (a1 is None or a1["amount"] is None) else t
            miss(lack, f"{t}↔商业发票的金额")
            chk(point, n1, "—", n2, "—", "—", "未核对")
            continue
        base, other = a1["amount"], a2["amount"]
        dv = abs(base - other)
        allow = abs(base) * atol
        if dv <= allow:
            chk(point, n1, money(base), n2, money(other),
                diff_text(base, other, "", base) + f"，容差 {money(q(allow))}", "通过")
        else:
            chk(point, n1, money(base), n2, money(other),
                diff_text(base, other, "", base) + f"，超容差 {money(q(allow))}", "差异")
            issue("✘", a2["docs"][0]["row"] if a2["docs"] else None, f"{t}↔商业发票",
                  f"金额差 {money(dv)}（{dv / base * 100:.2f}%），超过容差 {pct(atol)}："
                  f"发票 {money(base)}，{t} {money(other)}",
                  "报关金额和发票金额要一致；汇率、运保费差异要能说清，否则改到容差以内")

    # 品名
    for t in ("装箱单", "提单", "报关单", "合同"):
        n1, a1 = side("商业发票")
        n2, a2 = side(t)
        point = f"商业发票↔{t} 品名"
        if a1 is None or a2 is None:
            continue
        if not a1["names"] or not a2["names"]:
            issue("⚠", None, f"商业发票↔{t}", "有一边没填品名，这一项没核对",
                  "品名必填：去空格、全半角之后要能对上")
            chk(point, n1, "—", n2, "—", "—", "未核对")
            continue
        only1 = sorted(a1["names"] - a2["names"])
        only2 = sorted(a2["names"] - a1["names"])
        if not only1 and not only2:
            chk(point, n1, "、".join(sorted(a1["names"])), n2, "、".join(sorted(a2["names"])),
                "一致", "通过")
        else:
            d = []
            if only1:
                d.append(f"只在发票有：{'、'.join(only1)}")
            if only2:
                d.append(f"只在{t}有：{'、'.join(only2)}")
            chk(point, n1, "、".join(sorted(a1["names"])), n2, "、".join(sorted(a2["names"])),
                "；".join(d), "差异")
            issue("✘", a2["docs"][0]["row"] if a2["docs"] else None, f"商业发票↔{t}",
                  f"品名对不上（已去空格、全半角）：{'；'.join(d)}",
                  "按发票品名改一致；报关品名要和实际货物、HS 编码对得上，不能只改一个字")

    # 收货人、目的港
    ref_c = agg.get("商业发票", {}).get("consignee") or first_val(good, "consignee")
    ref_c_who = a_name("商业发票") if agg.get("商业发票", {}).get("consignee") else "对照表"
    for d in good:
        if not d["consignee"] or not ref_c:
            continue
        same = key(d["consignee"]) == key(ref_c)
        chk(f"收货人一致（对{ref_c_who}）", label(d), d["consignee"], ref_c_who, ref_c,
            "一致" if same else "不一致", "通过" if same else "差异")
        if not same:
            issue("✘", d["row"], label(d),
                  f"收货人和「{ref_c_who}」不一致：「{d['consignee']}」对「{ref_c}」",
                  "收货人（买方）全称必须一字不差：提单收货人错了要改单，不能靠备注解释")
    ref_p = agg.get("商业发票", {}).get("pod") or first_val(good, "pod")
    ref_p_who = a_name("商业发票") if agg.get("商业发票", {}).get("pod") else "对照表"
    for d in good:
        if not d["pod"] or not ref_p:
            continue
        same = key(d["pod"]) == key(ref_p)
        chk(f"目的港一致（对{ref_p_who}）", label(d), d["pod"], ref_p_who, ref_p,
            "一致" if same else "不一致", "通过" if same else "差异")
        if not same:
            issue("⚠", d["row"], label(d),
                  f"目的港和「{ref_p_who}」不一致：「{d['pod']}」对「{ref_p}」",
                  "目的港要全称一致（同名港口加国家）；港口写错提单会卸错地方")

    # 日期顺序
    order = (("商业发票", "提单", "发票日期 ≤ 提单日期"), ("商业发票", "报关单", "发票日期 ≤ 报关日期"),
             ("合同", "商业发票", "合同日期 ≤ 发票日期"))
    for t1, t2, point in order:
        a1, a2 = agg.get(t1), agg.get(t2)
        if not a1 or not a2 or a1["date_max"] is None or a2["date_max"] is None:
            chk(point, a_name(t1), fmt_d(a1["date_max"]) if a1 else "—",
                a_name(t2), fmt_d(a2["date_max"]) if a2 else "—", "—", "未核对")
            continue
        d1, d2 = a1["date_max"], a2["date_max"]
        ok = d1 <= d2
        chk(point, a_name(t1), fmt_d(d1), a_name(t2), fmt_d(d2),
            "顺" if ok else f"倒序 {(d2 - d1).days} 天", "通过" if ok else "差异")
        if not ok:
            issue("⚠", a2["docs"][0]["row"] if a2["docs"] else None, f"{t1}↔{t2}",
                  f"日期倒序：{t1} {d1.isoformat()}，{t2} {d2.isoformat()}（{t2}更早）",
                  "正常顺序是合同 → 发票 → 装箱单 / 报关 → 提单；日期填反或者补单了，改对再走下一步")

    for d in good:
        if d["date"] is None:
            d["status"] = "缺日期" if d["status"] == "正常" else d["status"]

    passed = [c for c in checks if c["verdict"] == "通过"]
    diff = [c for c in checks if c["verdict"] == "差异"]
    skip = [c for c in checks if c["verdict"] == "未核对"]
    lv_order = {"✘": 0, "⚠": 1, "·": 2}
    issues.sort(key=lambda p: (lv_order.get(p["lv"], 3), p["row"] or 0))

    return {"docs": docs, "good": good, "dup": dup, "checks": checks,
            "passed": passed, "diff": diff, "skip": skip, "issues": issues,
            "types": {t: len(agg[t]["docs"]) for t in TYPES if t in agg},
            "amount": sum((d["amount"] for d in good if d["amount"]), Decimal(0)),
            "tol": tol, "atol": atol}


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
        print("  ".join(pad(v, widths[i]) for i, v in enumerate(r)))


def print_issues(res, limit=12):
    for p in res["issues"][:limit]:
        where = f"第 {p['row']} 行" if p["row"] else ""
        print(f"  {p['lv']} {where}　{p['who']}：{p['what']}")
    rest = len(res["issues"]) - limit
    if rest > 0:
        print(f"  （还有 {rest} 条，见「差异清单」）")
    if not res["issues"]:
        print("  没发现问题。")


# ---------- Excel ----------

def _head(ws, row, head, fill, border, center, bold=True):
    from openpyxl.styles import Font
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = Font(bold=bold)
        c.fill = fill
        c.alignment = center
        c.border = border


def _sheets_style():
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
        "font": Font,
    }


def _kv(ws, r, k, v, st, bold_key=True):
    a = ws.cell(r, 1, k)
    if bold_key:
        a.font = st["font"](bold=True)
    b = ws.cell(r, 2, v)
    b.alignment = st["wrap"]
    return r + 1


def build_checkbook(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter

    st = _sheets_style()
    wb = Workbook()
    ws = wb.active
    ws.title = "核对表"
    ws["A1"] = "单证一致性核对表"
    ws["A1"].font = st["font"](bold=True, size=13)
    ws["A2"] = meta["note"]
    ws["A2"].font = st["font"](size=9, italic=True)
    head = ["序号", "核对点", "单证A", "单证A值", "单证B", "单证B值", "差异", "结论"]
    _head(ws, 4, head, st["head"], st["box"], st["center"])
    for i, c in enumerate(res["checks"], 1):
        r = i + 4
        vals = [i, c["point"], c["a_name"], c["a_val"], c["b_name"], c["b_val"],
                c["diff"], c["verdict"]]
        for j, v in enumerate(vals, 1):
            cell = ws.cell(r, j, v)
            cell.border = st["box"]
            if j > 1:
                cell.alignment = st["wrap"]
        fill = {"通过": st["green"], "差异": st["red"], "未核对": st["yellow"]}[c["verdict"]]
        ws.cell(r, 8).fill = fill
        ws.cell(r, 8).alignment = st["center"]
    for j, w in enumerate([6, 30, 24, 20, 24, 20, 40, 9], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A5"

    ws2 = wb.create_sheet("单证清单")
    head2 = ["行号", "单证类型", "单证号", "日期", "品名", "数量", "单价", "金额",
             "毛重kg", "净重kg", "件数", "收货人", "起运港", "目的港", "状态", "备注"]
    _head(ws2, 2, head2, st["head"], st["box"], st["center"])
    for i, d in enumerate(res["docs"], 3):
        vals = [d["row"], d["type"] or d["raw_type"], d["dno"], d["date"], d["name"],
                float(d["qty"]) if d["qty"] is not None else None,
                float(d["price"]) if d["price"] is not None else None,
                float(d["amount"]) if d["amount"] is not None else None,
                float(d["gross"]) if d["gross"] is not None else None,
                float(d["net"]) if d["net"] is not None else None,
                float(d["pkgs"]) if d["pkgs"] is not None else None,
                d["consignee"], d["pol"], d["pod"], d["status"], d["note"]]
        for j, v in enumerate(vals, 1):
            cell = ws2.cell(i, j, v)
            cell.border = st["box"]
            if j == 4:
                cell.number_format = "yyyy-mm-dd"
            if j in (6, 7, 8, 9, 10, 11):
                cell.number_format = "#,##0.00"
        if d["status"] != "正常":
            ws2.cell(i, 15).fill = st["yellow"]
    for j, w in enumerate([6, 12, 22, 12, 18, 10, 10, 14, 10, 10, 8, 24, 12, 14, 12, 24], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    ws2.freeze_panes = "A3"

    ws3 = wb.create_sheet("口径说明")
    ws3["A1"] = "这份核对表怎么来的"
    ws3["A1"].font = st["font"](bold=True, size=12)
    lines = [
        "一张单证一行：同一张单证有多行商品时，把数量、金额、毛重、净重、件数合成合计填一行，品名用「、」隔开。",
        f"金额 = 数量 × 单价：绝对容差 {money(res['tol'])}（--tol 可改），超了就报差异。",
        f"跨单证金额（报关单、合同对发票）：相对容差 {pct(res['atol'])}（--amount-tol 可改）。",
        "数量、件数按整数比，毛重、净重按 0.01 kg 容差比。",
        "品名比对先做归一化：去空格、全半角统一、去顿号逗号斜杠，再按品名集合比——顺序不同不算差异。",
        "收货人、目的港按文本比（同样去空格、全半角），以商业发票为基准。",
        "日期顺序：合同 ≤ 发票 ≤ 报关，发票 ≤ 提单；违者标 ⚠。",
        "差异一栏统一是「单证A值 − 单证B值」，带正负号。",
        "这类单证在表里一格不留（比如空运没有提单），相关核对记为「未核对」，不算通过也不算差异。",
        DISCLAIM,
    ]
    for i, t in enumerate(lines, 3):
        c = ws3.cell(i, 1, "· " + t)
        c.alignment = st["wrap"]
    ws3.column_dimensions["A"].width = 110
    wb.save(str(out))


def build_diff(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter

    st = _sheets_style()
    wb = Workbook()
    ws = wb.active
    ws.title = "差异清单"
    ws["A1"] = "差异清单（✘ 必须改、⚠ 留意）"
    ws["A1"].font = st["font"](bold=True, size=13)
    ws["A2"] = meta["note"]
    ws["A2"].font = st["font"](size=9, italic=True)
    head = ["级别", "行号", "单证 / 核对点", "什么问题", "怎么改"]
    _head(ws, 4, head, st["head"], st["box"], st["center"])
    for i, p in enumerate(res["issues"], 5):
        for j, v in enumerate([p["lv"], p["row"] or "", p["who"], p["what"], p["fix"]], 1):
            c = ws.cell(i, j, v)
            c.border = st["box"]
            c.alignment = st["wrap"]
        ws.cell(i, 1).alignment = st["center"]
        ws.cell(i, 1).fill = st["red"] if p["lv"] == "✘" else st["yellow"]
    for j, w in enumerate([6, 8, 26, 58, 52], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A5"

    ws2 = wb.create_sheet("统计")
    head2 = ["级别", "含义", "条数"]
    _head(ws2, 2, head2, st["head"], st["box"], st["center"])
    s = {"✘": 0, "⚠": 0, "·": 0}
    for p in res["issues"]:
        s[p["lv"]] = s.get(p["lv"], 0) + 1
    for i, (lv, mean) in enumerate((("✘", "必须改：数字对不上、缺关键字段，改完再走"),
                                    ("⚠", "留意：日期、收货人、目的港、缺单证，确认后处理"),
                                    ("·", "看一眼：可选字段缺失")), 3):
        for j, v in enumerate([lv, mean, s.get(lv, 0)], 1):
            c = ws2.cell(i, j, v)
            c.border = st["box"]
        ws2.cell(i, 1).fill = st["red"] if lv == "✘" else st["yellow"]
    for j, w in enumerate([8, 58, 8], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    wb.save(str(out))


def build_summary(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter

    st = _sheets_style()
    wb = Workbook()
    ws = wb.active
    ws.title = "汇总"
    ws["A1"] = "单证核对汇总"
    ws["A1"].font = st["font"](bold=True, size=13)
    r = 3
    r = _kv(ws, r, "数据来源", meta["source"], st)
    r = _kv(ws, r, "单证张数", len(res["good"]), st)
    for t in TYPES:
        if t in res["types"]:
            r = _kv(ws, r, f"  {t}", f"{res['types'][t]} 张", st, bold_key=False)
    r = _kv(ws, r, "重复单证号", f"{len(res['dup'])} 行（不参与核对）", st)
    r = _kv(ws, r, "涉及金额合计", money(res["amount"]), st)
    r += 1
    r = _kv(ws, r, "核对项合计", len(res["checks"]), st)
    r = _kv(ws, r, "  通过项", len(res["passed"]), st, bold_key=False)
    r = _kv(ws, r, "  差异项", len(res["diff"]), st, bold_key=False)
    r = _kv(ws, r, "  未核对项", len(res["skip"]), st, bold_key=False)
    r += 1
    s = {"✘": 0, "⚠": 0, "·": 0}
    for p in res["issues"]:
        s[p["lv"]] = s.get(p["lv"], 0) + 1
    r = _kv(ws, r, "✘ 必须改", s.get("✘", 0), st)
    r = _kv(ws, r, "⚠ 留意", s.get("⚠", 0), st)
    r = _kv(ws, r, "结论", "可以放行：核对项全部通过" if not res["diff"] and not s.get("✘")
            else "先改完 ✘ 再放行，差异项逐条对", st)
    ws.column_dimensions["A"].width = 20
    ws.column_dimensions["B"].width = 64

    ws2 = wb.create_sheet("按核对点")
    head = ["核对点", "通过", "差异", "未核对"]
    _head(ws2, 2, head, st["head"], st["box"], st["center"])
    pts = []
    for c in res["checks"]:
        if c["point"] not in pts:
            pts.append(c["point"])
    for i, p in enumerate(pts, 3):
        row = [p, 0, 0, 0]
        for c in res["checks"]:
            if c["point"] != p:
                continue
            row[{"通过": 1, "差异": 2, "未核对": 3}[c["verdict"]]] += 1
        for j, v in enumerate(row, 1):
            cell = ws2.cell(i, j, v)
            cell.border = st["box"]
        if row[2]:
            ws2.cell(i, 3).fill = st["red"]
        elif row[3]:
            ws2.cell(i, 4).fill = st["yellow"]
    for j, w in enumerate([32, 8, 8, 10], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    wb.save(str(out))


# ---------- 命令 ----------

def parse_pct(s):
    t = str(s).strip()
    try:
        if t.endswith("%"):
            v = Decimal(t[:-1].strip()) / 100
        else:
            v = Decimal(t)
            if v > Decimal("0.5"):
                v = v / 100
    except (InvalidOperation, ValueError):
        raise hk.UserError(f"--amount-tol 要写 1% 或 0.01：{s}")
    if v < 0:
        raise hk.UserError("--amount-tol 不能是负数")
    return v


def load_docs(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    sheets = open_book(f, a.sheet)
    if a.sheet:
        name, rows = sheets[0]
    else:
        best = (-1, None)
        for nm, rows in sheets:
            _, _, sc = find_header(rows)
            if sc > best[0]:
                best = (sc, (nm, rows))
        if best[0] < 0:
            raise hk.UserError("没找到单证对照表：表头里要有「单证类型」「单证号」，"
                               "再加上数量或金额；表头放在前几行，别合并单元格")
        name, rows = best[1]
    hrow, cols, sc = find_header(rows)
    if hrow is None:
        raise hk.UserError(f"「{name}」里没找到单证表头：需要「单证类型」「单证号」，"
                           "再加上数量或金额；表头放在前几行，别合并单元格")
    docs = parse_docs(rows, hrow, cols)
    if not docs:
        raise hk.UserError(f"「{name}」里只有表头，没有单证记录；先跑 sample 看看表该怎么填")
    return f, name, rows, hrow, cols, docs


def _tol(a):
    try:
        tol = Decimal(str(a.tol))
    except (InvalidOperation, ValueError):
        raise hk.UserError(f"--tol 要写数字（元）：{a.tol}")
    if tol < 0:
        raise hk.UserError("--tol 不能是负数")
    return tol, parse_pct(a.amount_tol)


def cmd_checkdocs(a):
    tol, atol = _tol(a)
    f, sheet, rows, hrow, cols, docs = load_docs(a)
    res = analyze(docs, tol, atol)

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    x1 = hk.new_path(out_dir / "单证核对表.xlsx")
    x2 = hk.new_path(out_dir / "差异清单.xlsx")
    x3 = hk.new_path(out_dir / "汇总.xlsx")
    meta = {
        "source": f"{f.name}（工作表「{sheet}」）",
        "note": (f"数据来源：{f.name}（工作表「{sheet}」）；金额=数量×单价容差 {money(tol)}，"
                 f"跨单证金额容差 {pct(atol)}。这张表只做字段比对，不替代正本审核。"),
    }
    build_checkbook(x1, res, meta)
    build_diff(x2, res, meta)
    build_summary(x3, res, meta)

    print(f"读表：{f.name}（工作表「{sheet}」）")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(CNAME[r] for r in ORDER if r in cols))
    print(f"\n一、单证 {len(res['good'])} 张"
          + (f"，另有 {len(res['dup'])} 行单证号重复（不计入）" if res["dup"] else ""))
    print_table(["类型", "单证号", "日期", "品名", "数量", "金额"],
                [[t, (d["dno"] or "—"), fmt_d(d["date"]) or "—", (d["name"] or "—")[:14],
                  qty_s(d["qty"]), money(d["amount"])] for t, d in
                 [(d["type"], d) for d in res["good"]]])
    print(f"\n二、核对 {len(res['checks'])} 项：通过 {len(res['passed'])}，"
          f"差异 {len(res['diff'])}，未核对 {len(res['skip'])}")
    rows_p = [[c["point"], c["a_val"], c["b_val"], c["diff"], c["verdict"]]
              for c in res["checks"] if c["verdict"] != "通过"][:12]
    if rows_p:
        print_table(["核对点", "单证A值", "单证B值", "差异", "结论"], rows_p)
    else:
        print("  全部通过。")
    print(f"\n三、问题 {len(res['issues'])} 条（✘ 必须改、⚠ 留意）")
    print_issues(res)

    print("\n已生成：")
    print(f"  {x1}")
    print("    核对表（逐项：单证A值、单证B值、差异、结论）+ 单证清单 + 口径说明")
    print(f"  {x2}")
    print("    差异清单 + 统计（✘ 必须改、⚠ 留意）")
    print(f"  {x3}")
    print("    汇总（单证数、通过项、差异项）+ 按核对点")
    print("\n改过对照表之后重新跑，同名文件不覆盖，会自动加 _2。")
    return 0


def cmd_check(a):
    if not a.file:
        print("内置例子自检（外贸单证一致性核对）")
        fails = []

        def ok(cond, msg):
            print(("  ✔ " if cond else "  ✘ ") + msg)
            if not cond:
                fails.append(msg)

        def D(row, typ, no, day, name="不锈钢保温杯", qty=None, price=None, amount=None,
              gross=None, net=None, pkgs=None, cons="NORDIC HOME AB", pol="NINGBO",
              pod="GOTHENBURG", date_=None):
            return {"row": row, "raw_type": typ, "type": canon_type(typ), "dno": no,
                    "date": date_ if date_ is not None else date(2026, 11, day),
                    "name": name, "qty": qty, "price": price, "amount": amount,
                    "gross": gross, "net": net, "pkgs": pkgs, "consignee": cons,
                    "pol": pol, "pod": pod, "note": "", "raw_date": f"2026-11-{day:02d}"}

        def run(ds, tol=Decimal("0.01"), atol=Decimal("0.01")):
            return analyze([dict(x, status="正常") for x in ds], tol, atol)

        def has(res, needle):
            return any(needle in p["what"] for p in res["issues"])

        def verd(res, point):
            got = [c["verdict"] for c in res["checks"] if c["point"] == point]
            return got[0] if got else None

        print("\n例子 1：五张单证一致，全部通过")
        base = [
            D(2, "合同", "HT-01", 20, amount=Decimal("24000"), name="不锈钢保温杯"),
            D(3, "商业发票", "FV-01", 25, qty=Decimal("2000"), price=Decimal("12"),
              amount=Decimal("24000"), gross=Decimal("1180"), net=Decimal("1000"), pkgs=Decimal("100")),
            D(4, "装箱单", "PL-01", 26, qty=Decimal("2000"), gross=Decimal("1180"),
              net=Decimal("1000"), pkgs=Decimal("100"), cons="", pod="", pol=""),
            D(5, "提单", "BL-01", 27, gross=Decimal("1180"), pkgs=Decimal("100"), name="不锈钢保温杯"),
            D(6, "报关单", "CD-01", 26, qty=Decimal("2000"), amount=Decimal("24000"),
              cons="", pol="", pod=""),
        ]
        r = run(base)
        ok(not r["diff"], f"差异项 0（实际 {len(r['diff'])}）")
        ok(len(r["checks"]) >= 14, f"核对项 ≥ 14（实际 {len(r['checks'])}）")
        ok(verd(r, "商业发票↔装箱单 数量") == "通过", "发票↔装箱单 数量 2000 = 2000 → 通过")
        ok(verd(r, "报关单↔商业发票 金额") == "通过", "报关单↔发票 金额 24000 = 24000 → 通过")
        ok(verd(r, "合同↔商业发票 金额") == "通过", "合同↔发票 金额 24000 = 24000 → 通过")

        print("\n例子 2：金额不等于数量 × 单价（12000 × 12 = 144000，写成 140000）")
        r2 = run([D(2, "商业发票", "FV-02", 25, qty=Decimal("12000"), price=Decimal("12"),
                    amount=Decimal("140000"), gross=Decimal("600"), net=Decimal("500"),
                    pkgs=Decimal("50")),
                  D(3, "装箱单", "PL-02", 25, qty=Decimal("12000"), gross=Decimal("600"),
                    net=Decimal("500"), pkgs=Decimal("50"), cons="", pod="", pol="")])
        ok(has(r2, "≠ 数量 × 单价"), f"差 4000 → 报 ✘（数量 × 单价 = 144,000）")
        ok(verd(r2, "金额 = 数量 × 单价") == "差异", "核对表里这一项结论是「差异」")

        print("\n例子 3：件数、毛重对不上")
        r3 = run([D(2, "商业发票", "FV-03", 25, qty=Decimal("2000"), price=Decimal("12"),
                    amount=Decimal("24000"), gross=Decimal("1180"), net=Decimal("1000"),
                    pkgs=Decimal("100")),
                  D(3, "装箱单", "PL-03", 25, qty=Decimal("2000"), gross=Decimal("1160"),
                    net=Decimal("1000"), pkgs=Decimal("102"), cons="", pod="", pol=""),
                  D(4, "提单", "BL-03", 25, gross=Decimal("1180"), pkgs=Decimal("100"))])
        ok(has(r3, "件数对不上"), "装箱单 102 件 vs 发票 100 件 → 报件数对不上")
        ok(has(r3, "毛重对不上"), "装箱单 1160 kg vs 发票 1180 kg → 报毛重差 20.00 kg")
        ok(verd(r3, "商业发票↔提单 件数") == "通过", "提单 100 件和发票一致 → 通过")

        print("\n例子 4：报关金额超 1% 容差")
        r4 = run([D(2, "商业发票", "FV-04", 25, qty=Decimal("2000"), price=Decimal("12"),
                    amount=Decimal("24000"), gross=Decimal("1180"), net=Decimal("1000"),
                    pkgs=Decimal("100")),
                  D(3, "报关单", "CD-04", 25, qty=Decimal("2000"), amount=Decimal("23400"),
                    cons="", pol="", pod="")])
        ok(has(r4, "超过容差"), "23400 对 24000 差 2.50% > 1% → 报超容差")
        r4b = run([D(2, "商业发票", "FV-04", 25, qty=Decimal("2000"), price=Decimal("12"),
                     amount=Decimal("24000"), gross=Decimal("1180"), net=Decimal("1000"),
                     pkgs=Decimal("100")),
                   D(3, "报关单", "CD-04", 25, qty=Decimal("2000"), amount=Decimal("23880"),
                     cons="", pol="", pod="")])
        ok(not has(r4b, "超过容差"), "23880 对 24000 差 0.50% ≤ 1% → 容差内，不报")

        print("\n例子 5：品名去空格、全半角后比对；真不一样才报")
        r5 = run([D(2, "商业发票", "FV-05", 25, name="不锈钢保温杯", qty=Decimal("2000"),
                    price=Decimal("12"), amount=Decimal("24000"), gross=Decimal("1180"),
                    net=Decimal("1000"), pkgs=Decimal("100")),
                  D(3, "装箱单", "PL-05", 25, name="不锈钢 保温杯　", qty=Decimal("2000"),
                    gross=Decimal("1180"), net=Decimal("1000"), pkgs=Decimal("100"), cons="", pod="", pol="")])
        ok(verd(r5, "商业发票↔装箱单 品名") == "通过", "「不锈钢 保温杯　」去空格后一致 → 通过")
        r5b = run([D(2, "商业发票", "FV-05", 25, name="不锈钢保温杯", qty=Decimal("2000"),
                     price=Decimal("12"), amount=Decimal("24000"), gross=Decimal("1180"),
                     net=Decimal("1000"), pkgs=Decimal("100")),
                   D(3, "装箱单", "PL-05", 25, name="不锈钢保温瓶", qty=Decimal("2000"),
                     gross=Decimal("1180"), net=Decimal("1000"), pkgs=Decimal("100"), cons="", pod="", pol="")])
        ok(has(r5b, "品名对不上"), "「保温杯」对「保温瓶」→ 报品名不一致")

        print("\n例子 6：收货人不一致、目的港不一致")
        r6 = run([D(2, "商业发票", "FV-06", 25, qty=Decimal("2000"), price=Decimal("12"),
                    amount=Decimal("24000"), gross=Decimal("1180"), net=Decimal("1000"),
                    pkgs=Decimal("100")),
                  D(3, "提单", "BL-06", 25, gross=Decimal("1180"), pkgs=Decimal("100"),
                    cons="NORDIC HOME AG", pod="GOTHENBURG", pol="")])
        ok(has(r6, "收货人"), "提单收货人 NORDIC HOME AG ≠ 发票 AB → 报不一致")
        r6b = run([D(2, "商业发票", "FV-06", 25, qty=Decimal("2000"), price=Decimal("12"),
                     amount=Decimal("24000"), gross=Decimal("1180"), net=Decimal("1000"),
                     pkgs=Decimal("100")),
                   D(3, "提单", "BL-06", 25, gross=Decimal("1180"), pkgs=Decimal("100"),
                     cons="NORDIC HOME AB", pod="GOTHENBURG, SWEDEN", pol="")])
        ok(has(r6b, "目的港") or has(r6b, "港口"), "目的港 GOTHENBURG, SWEDEN ≠ GOTHENBURG → 报不一致")

        print("\n例子 7：日期倒序（提单早于发票）")
        r7 = run([D(2, "商业发票", "FV-07", 25, qty=Decimal("2000"), price=Decimal("12"),
                    amount=Decimal("24000"), gross=Decimal("1180"), net=Decimal("1000"),
                    pkgs=Decimal("100")),
                  D(3, "提单", "BL-07", 24, gross=Decimal("1180"), pkgs=Decimal("100"))])
        ok(has(r7, "日期倒序"), "提单 11-24 早于发票 11-25 → 报 ⚠ 日期倒序")
        ok(verd(r7, "商业发票↔提单 件数") == "通过", "日期倒序不影响其他项")

        print("\n例子 8：单证号重复、类型不认识")
        r8 = run([D(2, "商业发票", "FV-08", 25, qty=Decimal("2000"), price=Decimal("12"),
                    amount=Decimal("24000"), gross=Decimal("1180"), net=Decimal("1000"),
                    pkgs=Decimal("100")),
                  D(3, "商业发票", "FV-08", 25, qty=Decimal("2000"), price=Decimal("12"),
                    amount=Decimal("24000"), gross=Decimal("1180"), net=Decimal("1000"),
                    pkgs=Decimal("100"))])
        ok(has(r8, "单证号和第 2 行重复"), "同一个发票号出现两次 → 报 ✘，第二行不参与核对")
        ok(len(r8["good"]) == 1, "重复的那行不计入单证张数（合计 1 张）")
        r8b = run([D(2, "商业发票", "FV-08", 25, qty=Decimal("2000"), price=Decimal("12"),
                     amount=Decimal("24000"), gross=Decimal("1180"), net=Decimal("1000"),
                     pkgs=Decimal("100")),
                   D(3, "装运单", "ZY-01", 25, qty=Decimal("2000"), amount=Decimal("24000"))])
        ok(has(r8b, "单证类型认不出"), "「装运单」不在五种里 → 报类型不认识")

        print("\n例子 9：缺关键字段、毛重小于净重")
        r9 = run([D(2, "商业发票", "FV-09", 25, qty=Decimal("2000"), price=Decimal("12"),
                    amount=Decimal("24000"), gross=Decimal("1180"), net=Decimal("1000"),
                    pkgs=Decimal("100")),
                  D(3, "提单", "BL-09", 25, gross=Decimal("1180"), pkgs=Decimal("100"), pol="")])
        ok(has(r9, "缺起运港"), "提单没填起运港 → 报 ⚠ 缺关键字段")
        r9b = run([D(2, "商业发票", "FV-09", 25, qty=Decimal("2000"), price=Decimal("12"),
                     amount=Decimal("24000"), gross=Decimal("1000"), net=Decimal("1180"),
                     pkgs=Decimal("100"))])
        ok(has(r9b, "毛重"), "毛重 1000 < 净重 1180 → 报毛重小于净重")

        print("\n例子 10：数量、金额不是正数")
        r10 = run([D(2, "商业发票", "FV-10", 25, qty=Decimal("-5"), price=Decimal("12"),
                     amount=Decimal("24000"), gross=Decimal("1180"), net=Decimal("1000"),
                     pkgs=Decimal("100"))])
        ok(has(r10, "不是正数"), "数量 -5 → 报数量不是正数")

        print("\n例子 11：缺一类单证时记「未核对」")
        r11 = run([D(2, "商业发票", "FV-11", 25, qty=Decimal("2000"), price=Decimal("12"),
                     amount=Decimal("24000"), gross=Decimal("1180"), net=Decimal("1000"),
                     pkgs=Decimal("100"))])
        ok(verd(r11, "商业发票↔提单 件数") == "未核对", "表里没有提单 → 发票↔提单件数记「未核对」")
        ok(any(p["lv"] == "⚠" and "没核对" in p["what"] for p in r11["issues"]),
           "同时报 ⚠ 提示缺单证")

        print("\n例子 12：容差可配")
        two = [D(2, "商业发票", "FV-12", 25, qty=Decimal("2000"), price=Decimal("12"),
                 amount=Decimal("24000"), gross=Decimal("1180"), net=Decimal("1000"),
                 pkgs=Decimal("100")),
               D(3, "报关单", "CD-12", 25, qty=Decimal("2000"), amount=Decimal("23880"),
                 cons="", pol="", pod="")]
        ok(not has(run(two, atol=Decimal("0.01")), "超过容差"), "默认 1%：23880 差 0.5% 不报")
        ok(has(run(two, atol=Decimal("0.001")), "超过容差"), "--amount-tol 0.1%：同样两个数报超容差")
        one = [D(2, "商业发票", "FV-13", 25, qty=Decimal("2000"), price=Decimal("12"),
                 amount=Decimal("24000.50"), gross=Decimal("1180"), net=Decimal("1000"),
                 pkgs=Decimal("100"))]
        ok(has(run(one), "≠ 数量 × 单价"), "金额 24000.50 差 0.50 > 0.01 → 报")
        ok(not has(run(one, tol=Decimal("1")), "≠ 数量 × 单价"), "--tol 1：差 0.50 在容差内，不报")

        print()
        if fails:
            print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
            return 1
        print("自检全部通过：金额=数量×单价、数量/金额为正、件数、毛重、净重、金额容差、品名归一化、"
              "收货人、目的港、日期倒序、单证号重复、类型不认识、缺字段、未核对、容差可配都对。")
        return 0

    tol, atol = _tol(a)
    f, sheet, rows, hrow, cols, docs = load_docs(a)
    res = analyze(docs, tol, atol)
    print(f"检查 {f.name}（工作表「{sheet}」）：单证 {len(res['good'])} 张，"
          f"核对 {len(res['checks'])} 项（通过 {len(res['passed'])}、差异 {len(res['diff'])}、"
          f"未核对 {len(res['skip'])}）\n")
    print_issues(res, limit=40)
    bad = sum(1 for p in res["issues"] if p["lv"] == "✘")
    warn = sum(1 for p in res["issues"] if p["lv"] == "⚠")
    print()
    if bad:
        print(f"结论：{bad} 处必须改（打 ✘ 的），{warn} 处留意；改完再跑 checkdocs 出核对表。")
        return 2
    if warn:
        print(f"结论：能出核对表，但有 {warn} 处建议先看一眼。")
        return 0
    print("结论：没问题，可以 checkdocs。")
    return 0


SAMPLE_ROWS = [
    # (类型, 单证号, 日, 品名, 数量, 单价, 金额, 毛重, 净重, 件数, 收货人, 起运港, 目的港, 备注)
    ("合同", "HT-2026-018", 20, "不锈钢保温杯", None, None, 24000, None, None, None,
     "NORDIC HOME AB", "", "GOTHENBURG", "先于发票签"),
    ("商业发票", "FV-2026-1108", 25, "不锈钢保温杯", 2000, 12, 24120, 1180, 1000, 100,
     "NORDIC HOME AB", "NINGBO", "GOTHENBURG", "故意留问题：金额 24120 ≠ 2000 × 12 = 24000"),
    ("装箱单", "PL-2026-1108", 26, "不锈钢保温杯 ", 2000, None, None, 1160, 1000, 102,
     "", "", "", "故意留问题：件数 102，毛重 1160；品名带全角空格"),
    ("提单", "BL-NB20261126", 24, "不锈钢保温杯", None, None, None, 1180, None, 100,
     "NORDIC HOME AG", "", "GOTHENBURG", "故意留问题：收货人 AG、日期早于发票、缺起运港"),
    ("报关单", "310120260000123456", 26, "不锈钢保温瓶", 2000, None, 23400, None, None, None,
     "", "", "", "故意留问题：品名「保温瓶」、金额 23400 超容差"),
    ("商业发票", "FV-2026-1108", 25, "不锈钢保温杯", 2000, 12, 24120, 1180, 1000, 100,
     "NORDIC HOME AB", "NINGBO", "GOTHENBURG", "故意留问题：单证号和第 3 行重复"),
    ("装运单", "ZY-2026-001", 26, "不锈钢保温杯", 2000, None, 24000, None, None, None,
     "", "", "", "故意留问题：类型不在五种里"),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    base = parse_date(a.date_from) or date.today()
    out = Path(a.out).expanduser() if a.out else Path.cwd() / "单证对照表.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "单证对照表.xlsx"
    out = hk.new_path(out)

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    wb = Workbook()
    ws = wb.active
    ws.title = "单证对照"
    ws["A1"] = "外贸单证对照表（示例，单证号、买卖双方、港口都是编的）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["单证类型", "单证号", "日期", "品名", "数量", "单价", "金额",
            "毛重kg", "净重kg", "件数", "收货人", "起运港", "目的港", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(SAMPLE_ROWS, 4):
        typ, no, day, name, qty, price, amount, gross, net, pkgs, cons, pol, pod, note = r
        d = date(base.year, base.month, 1) + timedelta(days=day - 1)
        for j, v in enumerate([typ, no, d, name, qty, price, amount, gross, net, pkgs,
                               cons, pol, pod, note], 1):
            c = ws.cell(i, j, v)
            if j == 3:
                c.number_format = "yyyy-mm-dd"
            if j in (5, 7, 8, 9, 10):
                c.number_format = "#,##0.00"
    for j, w in enumerate([11, 22, 12, 18, 9, 9, 12, 10, 10, 7, 18, 11, 14, 40], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("说明")
    ws2["A1"] = "这份示例故意留了这些情况"
    ws2["A1"].font = Font(bold=True, size=12)
    lines = [
        "一行一张单证：合同、商业发票、装箱单、提单、报关单各一张，另加两行问题示例。",
        "第 3 行 发票金额 24120 ≠ 2000 × 12 = 24000（差 120）→ 报金额不等于数量×单价。",
        "第 4 行 装箱单件数 102，发票和提单都是 100 → 报件数对不上；毛重 1160 对 1180 → 报重量差。",
        "第 4 行 品名「不锈钢保温杯 」带全角空格 → 归一化后一致，不报（演示去空格比对）。",
        "第 5 行 提单收货人 NORDIC HOME AG，其他是 AB → 报收货人不一致；缺起运港 → 报缺关键字段。",
        "第 5 行 提单日期比发票早一天 → 报日期倒序。",
        "第 6 行 报关单品名「不锈钢保温瓶」、金额 23400（差 2.99%）→ 报品名不一致、金额超容差。",
        "第 7 行 单证号 FV-2026-1108 和第 3 行重复 → 报单证号重复，这行不参与核对。",
        "第 8 行 类型写「装运单」，不在五种里 → 报类型不认识。",
        "跑 checkdocs 单证对照表.xlsx 看核对表和差异清单；改 --amount-tol 0.5% 看容差变化。",
    ]
    for i, t in enumerate(lines, 3):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 96

    wb.save(str(out))
    print(f"已存：{out}（单证对照 7 行 + 说明）")
    print("故意留的：金额≠数量×单价 1 处、件数差 1 处、重量差 1 处、金额超容差 1 处、"
          "品名不一致 1 处、收货人不一致 1 处、日期倒序 1 处、单证号重复 1 行、类型不认识 1 行。")
    print("\n接着跑：checkdocs 单证对照表.xlsx")
    print("　　　　check 单证对照表.xlsx　（只看问题，不出文件）")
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
    p = argparse.ArgumentParser(prog="wd.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("checkdocs", help="出单证核对表、差异清单、汇总三份 Excel")
    c.add_argument("file", help="单证对照表（xlsx/csv）")
    c.add_argument("--sheet", help="对照表在 Excel 的第几张表")
    c.add_argument("--tol", default=str(TOL), help="金额=数量×单价的绝对容差（元），默认 0.01")
    c.add_argument("--amount-tol", default="1%", help="跨单证金额比的相对容差，默认 1%%（也可写 0.01）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="查金额、件数、重量、金额差、品名、收货人、日期、单证号、类型")
    c.add_argument("file", nargs="?", help="单证对照表（不给就自检内置例子）")
    c.add_argument("--sheet", help="对照表在 Excel 的第几张表")
    c.add_argument("--tol", default=str(TOL))
    c.add_argument("--amount-tol", default="1%")

    c = s.add_parser("sample", help="造示例：五张单证 + 8 处预埋问题")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    c.add_argument("--date-from", help="示例日期按哪年哪月起排（默认今天所在月）")
    return hk.run(p, {"checkdocs": cmd_checkdocs, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
