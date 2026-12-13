"""合同涉税条款审查：读合同条款表（合同号、合同类型 货物/服务/建筑/租赁/运输、金额、含税否、
税率%、发票类型 专票/普票、付款节点、各节点金额、违约金、甲方、乙方），按类型核对税率
（货物 13%、服务 6%、建筑 9%、租赁 9%、运输 9%，不动产租赁 5% 另标），做价税分离，
查含税否为空、税率为 0 或越界、发票类型缺失、付款节点合计与合同金额不符（容差 0.01）、
违约金没写税费承担、甲乙方为空、合同号重复；出条款审查表、问题清单、汇总三份 Excel。
只按表里的条款算，不联网、不调模型，不是税务意见。"""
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

DISCLAIM = ("合同涉税条款审查只按表里的条款算：税率按合同类型的一般口径，含税、不含税按表里写的换算；"
            "简易计税、小规模、免税等特殊情形以合同和主管税务机关的口径为准。")

MAX_RATE = Decimal("13")          # 常见增值税税率的上限，超过多半是写错
TYPE_RATE = {"货物": Decimal("13"), "服务": Decimal("6"), "建筑": Decimal("9"),
             "租赁": Decimal("9"), "运输": Decimal("9")}
TYPE_HINT = {"货物": "销售货物", "服务": "现代服务/生活服务", "建筑": "建筑服务",
             "租赁": "不动产/动产租赁（一般计税 9%，不动产简易计税 5%）", "运输": "交通运输服务"}

# 关键词按顺序匹配：先认「建筑」「运输」「租赁」，再认「服务」，最后「货物」，
# 避免「设备租赁」被认成货物、「建筑服务」被认成服务。
TYPE_KEYWORDS = (
    ("建筑", ("建筑", "工程", "施工", "安装", "装饰", "装修", "总包", "分包")),
    ("运输", ("运输", "货运", "物流", "承运", "快递", "配送")),
    ("租赁", ("租赁", "出租", "房租", "不动产租赁", "设备租赁", "房屋租赁", "场地")),
    ("服务", ("服务", "技术", "咨询", "劳务", "设计", "维护", "软件", "广告", "审计",
              "培训", "代理", "管理", "开发")),
    ("货物", ("货物", "销售", "设备", "材料", "商品", "采购", "买卖", "产品", "供货", "钢材")),
)

ALIASES = {
    "contract_no": ("合同号", "合同编号", "编号", "合同编码", "合同代码", "合同"),
    "ctype": ("合同类型", "类型", "合同类别", "业务类型", "业务类别", "品目", "项目类型"),
    "amount": ("金额", "合同金额", "含税金额", "总金额", "合同总额", "合同价款", "价款", "总价"),
    "incl": ("含税否", "是否含税", "含税", "价税", "含税标识", "含税标志", "是否含税价"),
    "rate": ("税率%", "税率", "税率（%）", "税率(%)", "增值税率", "增值税税率", "税点"),
    "invoice": ("发票类型", "发票", "票种", "开票类型", "发票种类", "票据类型"),
    "node": ("付款节点", "节点", "付款期次", "期次", "付款阶段", "收款节点", "付款批次"),
    "node_amt": ("各节点金额", "节点金额", "本期金额", "分期金额", "付款金额", "本期付款"),
    "penalty": ("违约金", "违约金条款", "违约责任", "违约条款", "逾期违约金"),
    "party_a": ("甲方", "甲方单位", "采购方", "买方", "发包方", "委托方", "付款方"),
    "party_b": ("乙方", "乙方单位", "供应方", "卖方", "承包方", "受托方", "收款方"),
}
ORDER = ["contract_no", "ctype", "amount", "incl", "rate", "invoice", "node",
         "node_amt", "penalty", "party_a", "party_b"]
COL_NAME = {"contract_no": "合同号", "ctype": "合同类型", "amount": "金额", "incl": "含税否",
            "rate": "税率%", "invoice": "发票类型", "node": "付款节点", "node_amt": "各节点金额",
            "penalty": "违约金", "party_a": "甲方", "party_b": "乙方"}

TAX_WORDS = ("税", "含税", "不含税", "开票", "发票", "价税", "税前", "税后")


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


def score_cols(cols):
    if "contract_no" not in cols or "amount" not in cols:
        return -1
    return len(cols) + (2 if "ctype" in cols else 0) + (2 if "rate" in cols else 0)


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


# ---------- 解析 ----------

def D(x):
    return Decimal(str(x))


def q(x):
    return (x if isinstance(x, Decimal) else Decimal(str(x))).quantize(Decimal("0.01"),
                                                                      rounding=ROUND_HALF_UP)


def money(x):
    return "—" if x is None else f"{x:,.2f}"


def f2(x):
    return None if x is None else float(q(x))


def parse_money(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, Decimal):
        return v
    if isinstance(v, (int, float)):
        return Decimal(str(v))
    s = str(v).strip().replace(",", "").replace("，", "").replace(" ", "")
    if not s:
        return None
    s = s.replace("¥", "").replace("￥", "")
    m = re.search(r"[+-]?\d+(?:\.\d+)?", s)
    if not m:
        return None
    x = Decimal(m.group())
    if "亿" in s:
        x *= Decimal("100000000")
    elif "万" in s:
        x *= Decimal("10000")
    elif "千" in s:
        x *= Decimal("1000")
    return x


def parse_rate(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, Decimal):
        return v
    if isinstance(v, (int, float)):
        return Decimal(str(v))
    s = str(v).strip()
    if not s:
        return None
    if any(k in s for k in ("免税", "不征税", "零税率")):
        return Decimal("0")
    m = re.search(r"[+-]?\d+(?:\.\d+)?", s.replace("％", "%"))
    if not m:
        return None
    return Decimal(m.group())


def parse_incl(v):
    if v is None:
        return None
    if isinstance(v, bool):
        return v
    if isinstance(v, (int, float)):
        return bool(v) if v in (0, 1) else None
    t = norm(v)
    if not t:
        return None
    if "不含" in t or "未税" in t or "不含税" in t or t in ("否", "n", "no", "false", "0", "×"):
        return False
    if t in ("是", "y", "yes", "true", "1", "√", "对") or "含税" in t or "价税合计" in t:
        return True
    return None


def parse_type(v):
    s = norm(v)
    if not s:
        return None, ""
    for key, _ in TYPE_KEYWORDS:
        if s == key:
            return key, str(v).strip()
    for key, words in TYPE_KEYWORDS:
        for w in words:
            if w in s:
                return key, str(v).strip()
    return None, str(v).strip()


def parse_invoice(v):
    t = norm(v)
    if not t:
        return None
    if "专" in t:
        return "专票"
    if "普" in t:
        return "普票"
    return t


def split_tax(amount, rate, incl):
    """含税→不含税 = 金额 ÷ (1 + 税率/100)，税额 = 含税 − 不含税；
    不含税→含税 = 金额 × (1 + 税率/100)，税额 = 不含税 × 税率/100。"""
    if amount is None or rate is None:
        return None, None, None
    r = rate / Decimal(100)
    if incl:
        net = q(amount / (1 + r))
        tax = q(amount) - net
        gross = q(amount)
    else:
        net = q(amount)
        tax = q(amount * r)
        gross = net + tax
    return net, tax, gross


def parse_rows(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        ct = str(g("contract_no") or "").strip()
        if ct.startswith(("合计", "小计", "总计", "本页合计")):
            continue
        ctype, raw_type = parse_type(g("ctype"))
        invoice = str(g("invoice") or "").strip()
        rec = {
            "row": i + 1,
            "ct": ct,
            "ctype": ctype,
            "ctype_raw": raw_type,
            "amount": parse_money(g("amount")),
            "incl": parse_incl(g("incl")),
            "rate": parse_rate(g("rate")),
            "invoice": invoice,
            "invoice_kind": parse_invoice(invoice),
            "node": str(g("node") or "").strip(),
            "node_amt": parse_money(g("node_amt")),
            "penalty": str(g("penalty") or "").strip(),
            "party_a": str(g("party_a") or "").strip(),
            "party_b": str(g("party_b") or "").strip(),
        }
        out.append(rec)
    return out


# ---------- 计算 ----------

def analyze(recs, tolerance):
    rows, problems = [], []
    seen = set()

    def add(lv, rec, field, what, fix, basis=""):
        ct = rec.get("ct", "") if rec else ""
        key = (ct, field, what) if ct else None
        if key is not None and key in seen:
            return
        if key is not None:
            seen.add(key)
        problems.append({"lv": lv, "row": rec["row"] if rec else None, "ct": ct,
                         "field": field, "what": what, "fix": fix, "basis": basis})

    for rec in recs:
        r = dict(rec)
        ct = rec["ct"]
        if not ct:
            add("✘", rec, "合同号", "合同号为空", "补上合同编号；同一合同的多个付款节点用同一个合同号")
        ctype, rate = rec["ctype"], rec["rate"]
        expected = TYPE_RATE.get(ctype)

        if not rec["ctype_raw"]:
            add("⚠", rec, "合同类型", "合同类型未写", "填 货物 / 服务 / 建筑 / 租赁 / 运输 之一")
        elif ctype is None:
            add("⚠", rec, "合同类型", f"合同类型不认识：{rec['ctype_raw']}",
                "改成 货物 / 服务 / 建筑 / 租赁 / 运输；认不出的按表里税率试算，税率没法核对")

        amount = rec["amount"]
        if amount is None:
            add("✘", rec, "金额", "合同金额缺失", "补上合同金额；金额是节点合计的核对基准")
        elif amount < 0:
            add("⚠", rec, "金额", "合同金额是负数", "金额写正数；红字合同在备注里说明")

        incl = rec["incl"]
        if incl is None:
            add("✘", rec, "含税否", "含税未写（价税分离按不含税试算）",
                "填 是（金额含税）或 否（金额不含税）；不填价税分离和税额都会差")

        if rate is None:
            add("✘", rec, "税率", "税率未写", "填 13 / 9 / 6 / 5 / 3 这样的百分数，免税写 0 并备注")
        elif rate == 0:
            add("✘", rec, "税率", "税率为 0（免税或不征税？）",
                "确认是不是免税、不征税项目；是就在备注写政策依据，不是就补正确税率")
        elif rate < 0 or rate > MAX_RATE:
            add("✘", rec, "税率", f"税率越界：{rate}%", f"常见税率 5%、6%、9%、13%，超过 {MAX_RATE}% 多半是写错")
        elif expected is not None:
            if ctype == "租赁" and rate == Decimal("5"):
                add("·", rec, "税率", "租赁按 5%（不动产租赁/简易计税）",
                    "确认是不动产租赁或老项目简易计税；一般计税应为 9%")
            elif rate != expected:
                extra = "，像是把百分数写成了小数（13% 写成 0.13）" if 0 < rate < 1 else ""
                add("⚠", rec, "税率",
                    f"税率不符：{ctype} 一般 {expected}%，表里 {rate}%{extra}",
                    f"核对合同；{TYPE_HINT[ctype]}一般适用 {expected}%，小规模或简易计税要备注说明")

        kind = rec["invoice_kind"]
        if not rec["invoice"]:
            add("⚠", rec, "发票类型", "发票缺失：没写发票类型（专票/普票）",
                "填 专票 或 普票；专票才能抵扣进项，和报价口径直接相关")
        elif kind not in ("专票", "普票"):
            add("⚠", rec, "发票类型", f"发票类型认不出：{rec['invoice']}",
                "填 专票 / 普票（增值税专用发票 / 增值税普通发票）")

        pen = rec["penalty"]
        if not pen:
            add("⚠", rec, "违约金", "违约金无约定",
                "加一条：违约金按合同总额的百分之几，是否含税、由谁开票")
        elif not any(w in pen for w in TAX_WORDS):
            add("⚠", rec, "违约金", "违约金没写税费承担（含税吗、谁开票）",
                "补一句：违约金为含税/不含税金额，收款方按适用税率开具发票")

        if not rec["party_a"]:
            add("⚠", rec, "甲方", "甲方为空", "补上甲方全称，和营业执照一致")
        if not rec["party_b"]:
            add("⚠", rec, "乙方", "乙方为空", "补上乙方全称，和营业执照一致")

        if not rec["node"]:
            add("·", rec, "付款节点", "付款节点没写", "写上 预付款 / 到货款 / 验收款 / 质保金，节点合计才好核对")

        base = rec["node_amt"] if rec["node_amt"] is not None else amount
        net, tax, gross = (None, None, None)
        if base is not None and rate is not None and rate >= 0:
            net, tax, gross = split_tax(base, rate, incl is True)
        r.update({"base": base, "net": net, "tax": tax, "gross": gross})

        if ctype is None:
            judge = "类型认不出，按表里税率"
        elif rate is None:
            judge = f"缺税率（{ctype} 一般 {expected}%）"
        elif rate == 0:
            judge = f"0%（{ctype} 一般 {expected}%），确认免税/不征税"
        elif rate < 0 or rate > MAX_RATE:
            judge = f"越界（{ctype} 一般 {expected}%）"
        elif ctype == "租赁" and rate == Decimal("5"):
            judge = "5%：不动产租赁/简易计税（一般计税 9%）"
        elif rate == expected:
            judge = f"符合（{ctype} 一般 {expected}%）"
        else:
            judge = f"不符（{ctype} 一般 {expected}%，表里 {rate}%）"
        r["rate_judge"] = judge

        if not rec["invoice"]:
            inv_judge = "没写"
        elif kind == "专票":
            inv_judge = "专票：可抵扣（需一般纳税人）"
        elif kind == "普票":
            inv_judge = "普票：多数不能抵扣"
        else:
            inv_judge = f"认不出：{rec['invoice']}"
        r["invoice_judge"] = inv_judge

        if incl is None:
            mode = f"含税否未写，按不含税试算：{money(base)} × (1 + {rate}%)" if rate is not None else ""
        elif incl:
            mode = f"{money(base)} ÷ (1 + {rate}%) = {money(net)}，税额 {money(tax)}" if rate is not None else ""
        else:
            mode = f"{money(base)} × (1 + {rate}%) = {money(gross)}，税额 {money(tax)}" if rate is not None else ""
        r["mode"] = mode
        if rec["node_amt"] is not None:
            r["basis"] = "节点金额"
        elif rec["node"]:
            r["basis"] = "该行没写节点金额，按合同金额"
        else:
            r["basis"] = "合同金额"

        if amount and base is not None and amount != 0:
            r["share"] = (base / amount * 100).quantize(Decimal("0.01"), ROUND_HALF_UP)
        else:
            r["share"] = None
        rows.append(r)

    # ---------- 按合同汇总 ----------
    conts, ct_rows = {}, {}
    for r in rows:
        key = r["ct"] or f"@row{r['row']}"
        conts.setdefault(key, []).append(r)
        ct_rows.setdefault(key, []).append(r["row"])

    contracts = []
    for key, rs in conts.items():
        first = rs[0]
        ct = first["ct"]
        amounts = [r["amount"] for r in rs if r["amount"] is not None]
        amount = amounts[0] if amounts else None
        nodes = [r["node_amt"] for r in rs if r["node_amt"] is not None]
        node_sum = sum(nodes, Decimal("0"))
        missing = len(rs) - len(nodes)
        if len(rs) == 1 and not nodes and amount is not None:
            node_sum = amount          # 单节点合同没写节点金额：默认就是合同全额
            missing = 0
        diff = None
        if amount is not None and (nodes or len(rs) > 1):
            diff = q(node_sum - amount)

        if ct:
            dups = {}
            for r in rs:
                k = (r["ct"], r["node"])
                dups.setdefault(k, []).append(r)
            for k, group in dups.items():
                if len(group) > 1:
                    label = f"「{k[1]}」" if k[1] else "（没写付款节点）"
                    add("✘", group[1], "合同号", f"合同号重复：{ct} {label}登记了 {len(group)} 次",
                        "删掉重复行；同一合同的多个节点要用不同的节点名称")
            core = ("ctype", "amount", "incl", "rate", "invoice", "party_a", "party_b")
            diff_fields = []
            for f in core:
                vals = {str(r[f]) for r in rs if r[f] not in (None, "", Decimal("0"))}
                if len(vals) > 1:
                    diff_fields.append(COL_NAME[f])
            if diff_fields:
                add("⚠", first, "合同号", f"同一合同号条款不一致：{'、'.join(diff_fields)}",
                    "同一合同号的合同类型、金额、税率、发票和甲乙方要一致；不一致的拆成不同合同号")

        if len(rs) > 1 and missing and nodes:
            add("⚠", first, "付款节点", f"有 {missing} 行没写节点金额",
                "每个付款节点都填金额，节点合计才核得准")
        if amount is not None and diff is not None and abs(diff) > tolerance:
            direction = "少" if diff < 0 else "多"
            add("✘", first, "付款节点",
                f"节点合计不符：各节点金额合计 {money(node_sum)}，合同金额 {money(amount)}，"
                f"{direction} {money(abs(diff))}",
                "按付款比例重算节点金额；节点合计要和合同金额一致，容差 0.01")

        incl = next((r["incl"] for r in rs if r["incl"] is not None), False)
        rate = next((r["rate"] for r in rs if r["rate"] is not None), None)
        net = tax = gross = None
        if amount is not None and rate is not None and rate >= 0:
            net, tax, gross = split_tax(amount, rate, incl)

        prob = [p for p in problems if (p["ct"] == ct and ct) or
                (not ct and p["row"] in [x["row"] for x in rs])]
        bad = sum(1 for p in prob if p["lv"] == "✘")
        warn = sum(1 for p in prob if p["lv"] == "⚠")
        contracts.append({
            "key": key, "ct": ct or "（未写合同号）", "ctype": first["ctype"],
            "n": len(rs), "amount": amount, "node_sum": node_sum if (nodes or diff is not None) else None,
            "diff": diff, "net": net, "tax": tax, "gross": gross,
            "incl": incl if any(r["incl"] is not None for r in rs) else None,
            "rate": rate, "invoice": first["invoice"], "party_a": first["party_a"],
            "party_b": first["party_b"], "bad": bad, "warn": warn, "rows": [x["row"] for x in rs],
        })

    for c in contracts:
        info = sum(1 for p in problems if p["lv"] == "·" and
                   ((p["ct"] == c["ct"] and c["ct"] != "（未写合同号）") or
                    (c["ct"] == "（未写合同号）" and p["row"] in c["rows"])))
        if c["bad"]:
            c["status"] = f"✘ {c['bad']} 项必须改"
        elif c["warn"]:
            c["status"] = f"⚠ {c['warn']} 项留意"
        elif info:
            c["status"] = f"· {info} 项看一眼"
        else:
            c["status"] = "✔ 通过"

    by_type = {}
    for c in contracts:
        t = c["ctype"] or "未识别"
        b = by_type.setdefault(t, {"contracts": 0, "amount": Decimal("0"), "net": Decimal("0"),
                                   "tax": Decimal("0"), "bad": 0, "warn": 0})
        b["contracts"] += 1
        b["amount"] += c["amount"] or Decimal("0")
        b["net"] += c["net"] or Decimal("0")
        b["tax"] += c["tax"] or Decimal("0")
        b["bad"] += c["bad"]
        b["warn"] += c["warn"]

    tot = {
        "rows": len(rows),
        "contracts": len([c for c in contracts if c["ct"] != "（未写合同号）"]),
        "amount": sum((c["amount"] for c in contracts if c["amount"] is not None), Decimal("0")),
        "net": sum((c["net"] for c in contracts if c["net"] is not None), Decimal("0")),
        "tax": sum((c["tax"] for c in contracts if c["tax"] is not None), Decimal("0")),
        "gross": sum((c["gross"] for c in contracts if c["gross"] is not None), Decimal("0")),
    }
    for lv in ("✘", "⚠", "·"):
        tot[lv] = sum(1 for p in problems if p["lv"] == lv)

    # 每份合同的问题级别，用来给审查表上色
    flags = {}
    for c in contracts:
        lvs = {p["lv"] for p in problems if p["ct"] == c["ct"] and c["ct"] != "（未写合同号）"}
        if c["ct"] == "（未写合同号）":
            lvs = {p["lv"] for p in problems if p["row"] in c["rows"]}
        flags[c["key"]] = lvs

    return {"rows": rows, "contracts": contracts, "by_type": by_type, "problems": problems,
            "totals": tot, "flags": flags}


# ---------- 排版 ----------

def dw(s):
    return sum(2 if unicodedata.east_asian_width(ch) in ("W", "F", "A") else 1 for ch in str(s))


def pad(s, n, right=False):
    k = max(n - dw(s), 0)
    return " " * k + str(s) if right else str(s) + " " * k


def print_table(head, rows):
    widths = [max([dw(h)] + [dw(r[i]) for r in rows]) for i, h in enumerate(head)]
    print("  ".join(pad(h, widths[i]) for i, h in enumerate(head)))
    print("  ".join("-" * w for w in widths))
    for r in rows:
        print("  ".join(pad(v, widths[i], right=(i > 0 and bool(re.fullmatch(r"-?[\d,.]+%?", str(v)))))
                       for i, v in enumerate(r)))


# ---------- Excel ----------

def _head(ws, row, head, fill, border, center, bold=True):
    from openpyxl.styles import Font
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = Font(bold=bold)
        c.fill = fill
        c.alignment = center
        c.border = border


def build_review(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    green = PatternFill("solid", fgColor="E2EFDA")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")

    head = ["序号", "行号", "合同号", "合同类型", "合同金额", "含税否", "税率%", "拆分依据",
            "不含税金额", "税额", "含税金额", "价税分离算式", "税率判断", "发票类型", "发票判断",
            "付款节点", "节点金额", "节点占比", "违约金税费约定", "甲方", "乙方", "提示"]

    wb = Workbook()
    ws = wb.active
    ws.title = "条款审查"
    t = res["totals"]
    ws.append([f"合同涉税条款审查表（{t['contracts']} 份合同、{t['rows']} 行；"
               f"合同金额 {money(t['amount'])}，不含税 {money(t['net'])}，税额 {money(t['tax'])}）"])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append([meta["note"]])
    ws.append(head)
    _head(ws, 3, head, head_fill, box, center)

    hints = {}
    for p in res["problems"]:
        hints.setdefault((p["ct"], p["row"]), []).append(p["what"])
    # 合同级问题按合同号挂到每一行
    ct_hints = {}
    for p in res["problems"]:
        if p["ct"]:
            ct_hints.setdefault(p["ct"], []).append(p["what"])

    for i, r in enumerate(res["rows"], 1):
        key = r["ct"] or f"@row{r['row']}"
        rp = [p["what"] for p in res["problems"] if p["row"] == r["row"]]
        extra = [h for h in ct_hints.get(r["ct"], []) if h not in rp]
        hint = "；".join(dict.fromkeys(rp + extra))
        ws.append([i, r["row"], r["ct"], r["ctype_raw"], f2(r["amount"]),
                   "" if r["incl"] is None else ("是" if r["incl"] else "否"),
                   f2(r["rate"]), r["basis"], f2(r["net"]), f2(r["tax"]), f2(r["gross"]),
                   r["mode"], r["rate_judge"], r["invoice"], r["invoice_judge"],
                   r["node"], f2(r["node_amt"]),
                   None if r["share"] is None else float(r["share"]) / 100,
                   r["penalty"], r["party_a"], r["party_b"], hint])
        row = i + 3
        for j in range(1, len(head) + 1):
            ws.cell(row, j).border = box
        for j in (9, 10, 11, 17):
            ws.cell(row, j).number_format = "#,##0.00"
        ws.cell(row, 18).number_format = "0.00%"
        lvs = res["flags"].get(key, set())
        if "✘" in lvs:
            fill = red
        elif "⚠" in lvs or "·" in lvs:
            fill = yellow
        else:
            fill = green
        for j in range(1, len(head) + 1):
            ws.cell(row, j).fill = fill
        ws.cell(row, 12).alignment = Alignment(vertical="top", wrap_text=True)
        ws.cell(row, 22).alignment = Alignment(vertical="top", wrap_text=True)

    tot_row = len(res["rows"]) + 4
    ws.cell(tot_row, 1, "合计").font = Font(bold=True)
    ws.cell(tot_row, 3, f"{t['contracts']} 份合同").font = Font(bold=True)
    ws.cell(tot_row, 5, f2(t["amount"])).font = Font(bold=True)
    ws.cell(tot_row, 9, f2(t["net"])).font = Font(bold=True)
    ws.cell(tot_row, 10, f2(t["tax"])).font = Font(bold=True)
    ws.cell(tot_row, 11, f2(t["gross"])).font = Font(bold=True)
    for j in range(1, len(head) + 1):
        ws.cell(tot_row, j).font = Font(bold=True)
        ws.cell(tot_row, j).fill = green
        ws.cell(tot_row, j).border = box
    for j in (5, 9, 10, 11):
        ws.cell(tot_row, j).number_format = "#,##0.00"

    for j, w in enumerate([6, 6, 14, 11, 14, 8, 8, 20, 14, 12, 14, 34, 30, 9, 24,
                           16, 13, 9, 24, 14, 14, 46], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "D4"

    ws2 = wb.create_sheet("口径说明")
    ws2["A1"] = "这张表怎么算的"
    ws2["A1"].font = Font(bold=True, size=12)
    notes = [
        ("含税 → 不含税", "不含税 = 金额 ÷ (1 + 税率/100)；税额 = 金额 − 不含税"),
        ("不含税 → 含税", "含税 = 金额 × (1 + 税率/100)；税额 = 金额 × 税率/100"),
        ("税率口径", "货物 13%、服务 6%、建筑 9%、租赁 9%（不动产租赁简易计税 5% 另标）、运输 9%"),
        ("节点合计", "同一合同号的各节点金额相加，和合同金额比，容差 0.01（--tolerance 可改）"),
        ("合同号重复", "同一合同号 + 同一付款节点出现多次；同一合同的多个节点用不同节点名"),
        ("违约金", "只看条款里有没有写税费承担和开票；有没有写金额、金额合不合理要人工看"),
        ("拆分依据", "优先按节点金额做价税分离；没写节点金额的按合同金额，单节点合同默认全额"),
        ("口径", "只按表里的条款算；简易计税、小规模、免税等特殊情形以合同和主管税务机关口径为准"),
    ]
    for i, (k, v) in enumerate(notes, 3):
        ws2.cell(i, 1, k).font = Font(bold=True)
        ws2.cell(i, 2, v)
        ws2.cell(i, 1).border = box
        ws2.cell(i, 2).border = box
        ws2.cell(i, 2).alignment = Alignment(vertical="top", wrap_text=True)
    ws2.column_dimensions["A"].width = 16
    ws2.column_dimensions["B"].width = 82

    wb.save(str(out))


def build_issues(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")

    wb = Workbook()
    ws = wb.active
    ws.title = "问题清单"
    head = ["级别", "行号", "合同号", "字段", "问题", "怎么改", "依据"]
    ws.append(head)
    _head(ws, 1, head, head_fill, box, center)
    for i, p in enumerate(res["problems"], 2):
        ws.append([p["lv"], p["row"] or "", p["ct"], p["field"], p["what"], p["fix"], p["basis"]])
        fill = red if p["lv"] == "✘" else (yellow if p["lv"] == "⚠" else None)
        for j in range(1, len(head) + 1):
            ws.cell(i, j).border = box
            ws.cell(i, j).alignment = Alignment(vertical="top", wrap_text=True)
            if fill:
                ws.cell(i, j).fill = fill
    for j, w in enumerate([6, 7, 15, 12, 52, 58, 30], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A2"

    ws2 = wb.create_sheet("统计")
    ws2.append(["级别", "条数", "说明"])
    _head(ws2, 1, ["级别", "条数", "说明"], head_fill, box, center)
    lv_desc = {"✘": "必须改：价税分离和税率核对会算错",
               "⚠": "留意：条款缺项或者税率和类型对不上",
               "·": "看一眼：不影响合计"}
    for i, lv in enumerate(("✘", "⚠", "·"), 2):
        ws2.cell(i, 1, lv).border = box
        ws2.cell(i, 2, sum(1 for p in res["problems"] if p["lv"] == lv)).border = box
        ws2.cell(i, 3, lv_desc[lv]).border = box
    ws2.cell(5, 1, "合计").font = Font(bold=True)
    ws2.cell(5, 2, len(res["problems"])).font = Font(bold=True)
    ws2.cell(5, 3, "行号是原表里的行号，从 1 数").font = Font(bold=True)
    ws2.column_dimensions["A"].width = 8
    ws2.column_dimensions["B"].width = 8
    ws2.column_dimensions["C"].width = 46

    ws3 = wb.create_sheet("按字段")
    ws3.append(["字段", "✘", "⚠", "·", "合计"])
    _head(ws3, 1, ["字段", "✘", "⚠", "·", "合计"], head_fill, box, center)
    fields = list(dict.fromkeys(p["field"] for p in res["problems"]))
    for i, f in enumerate(fields, 2):
        ws3.cell(i, 1, f).border = box
        for j, lv in enumerate(("✘", "⚠", "·"), 2):
            ws3.cell(i, j, sum(1 for p in res["problems"] if p["field"] == f and p["lv"] == lv)).border = box
        ws3.cell(i, 5, sum(1 for p in res["problems"] if p["field"] == f)).border = box
    ws3.column_dimensions["A"].width = 14
    for j in "BCDE":
        ws3.column_dimensions[j].width = 8

    wb.save(str(out))


def build_summary(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    green = PatternFill("solid", fgColor="E2EFDA")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")

    wb = Workbook()
    ws = wb.active
    ws.title = "按合同"
    head = ["合同号", "合同类型", "行数", "合同金额", "节点合计", "节点差异", "含税否", "税率%",
            "不含税金额", "税额", "含税金额", "发票类型", "甲方", "乙方", "✘", "⚠", "结论"]
    ws.append(head)
    _head(ws, 1, head, head_fill, box, center)
    for i, c in enumerate(res["contracts"], 2):
        ws.append([c["ct"], c["ctype"] or "未识别", c["n"], f2(c["amount"]), f2(c["node_sum"]),
                   f2(c["diff"]), "" if c["incl"] is None else ("是" if c["incl"] else "否"),
                   f2(c["rate"]), f2(c["net"]), f2(c["tax"]), f2(c["gross"]),
                   c["invoice"], c["party_a"], c["party_b"], c["bad"], c["warn"], c["status"]])
        for j in range(1, len(head) + 1):
            ws.cell(i, j).border = box
        for j in (4, 5, 6, 9, 10, 11):
            ws.cell(i, j).number_format = "#,##0.00"
    t = res["totals"]
    tr = len(res["contracts"]) + 2
    ws.cell(tr, 1, "合计").font = Font(bold=True)
    ws.cell(tr, 3, t["rows"]).font = Font(bold=True)
    ws.cell(tr, 4, f2(t["amount"])).font = Font(bold=True)
    ws.cell(tr, 9, f2(t["net"])).font = Font(bold=True)
    ws.cell(tr, 10, f2(t["tax"])).font = Font(bold=True)
    ws.cell(tr, 11, f2(t["gross"])).font = Font(bold=True)
    ws.cell(tr, 15, t["✘"]).font = Font(bold=True)
    ws.cell(tr, 16, t["⚠"]).font = Font(bold=True)
    for j in range(1, len(head) + 1):
        ws.cell(tr, j).font = Font(bold=True)
        ws.cell(tr, j).fill = green
        ws.cell(tr, j).border = box
    for j in (4, 5, 6, 9, 10, 11):
        ws.cell(tr, j).number_format = "#,##0.00"
    for j, w in enumerate([15, 11, 7, 14, 14, 13, 8, 8, 14, 12, 14, 10, 16, 16, 6, 6, 14], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "B2"

    ws2 = wb.create_sheet("按类型")
    head2 = ["合同类型", "合同数", "合同金额", "不含税金额", "税额", "一般税率", "✘", "⚠"]
    ws2.append(head2)
    _head(ws2, 1, head2, head_fill, box, center)
    for i, (k, v) in enumerate(sorted(res["by_type"].items(),
                                      key=lambda kv: (-float(kv[1]["amount"]), kv[0])), 2):
        ws2.append([k, v["contracts"], f2(v["amount"]), f2(v["net"]), f2(v["tax"]),
                    f"{TYPE_RATE[k]}%" if k in TYPE_RATE else "—", v["bad"], v["warn"]])
        for j in range(1, len(head2) + 1):
            ws2.cell(i, j).border = box
        for j in (3, 4, 5):
            ws2.cell(i, j).number_format = "#,##0.00"
    for j, w in enumerate([12, 9, 16, 16, 14, 10, 6, 6], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    ws3 = wb.create_sheet("口径说明")
    ws3["A1"] = "汇总怎么算的"
    ws3["A1"].font = Font(bold=True, size=12)
    notes = [
        ("合同金额", f"{t['contracts']} 份合同，按合同号去重后相加；同一合同的多行只算一次"),
        ("不含税 / 税额", "每份合同按合同金额和税率做一次价税分离，再相加"),
        ("节点合计", "各节点金额相加；单节点合同没写节点金额的按合同金额算"),
        ("按类型", "按合同类型汇总，认不出的单列「未识别」，税率不好核对"),
        ("试算", "含税否没写的合同，汇总里按不含税试算，结论列会标 ✘，改完重跑"),
        ("口径", "只按表里的条款算，不是税务意见；特殊计税方式以主管税务机关口径为准"),
    ]
    for i, (k, v) in enumerate(notes, 3):
        ws3.cell(i, 1, k).font = Font(bold=True)
        ws3.cell(i, 2, v)
        ws3.cell(i, 1).border = box
        ws3.cell(i, 2).border = box
        ws3.cell(i, 2).alignment = Alignment(vertical="top", wrap_text=True)
    ws3.column_dimensions["A"].width = 16
    ws3.column_dimensions["B"].width = 76

    wb.save(str(out))


# ---------- 控制台 ----------

def build_overview(res, meta):
    t = res["totals"]
    print(f"合同 {t['contracts']} 份、{t['rows']} 行；合同金额 {money(t['amount'])}，"
          f"不含税 {money(t['net'])}，税额 {money(t['tax'])}，含税 {money(t['gross'])}")

    print("\n一、按合同")
    rows = []
    for c in res["contracts"][:15]:
        rows.append([c["ct"], c["ctype"] or "未识别", money(c["amount"]),
                     "—" if c["rate"] is None else f"{c['rate']}%",
                     money(c["net"]), money(c["tax"]), money(c["node_sum"]),
                     money(c["diff"]) if c["diff"] is not None else "—", c["status"]])
    if rows:
        print_table(["合同号", "类型", "合同金额", "税率", "不含税", "税额", "节点合计", "差异", "结论"], rows)
    if len(res["contracts"]) > 15:
        print(f"  （还有 {len(res['contracts']) - 15} 份，见汇总.xlsx）")

    print("\n二、按类型")
    rows = []
    for k, v in sorted(res["by_type"].items(), key=lambda kv: (-float(kv[1]["amount"]), kv[0])):
        rows.append([k, v["contracts"], money(v["amount"]), money(v["net"]), money(v["tax"]),
                     f"{TYPE_RATE[k]}%" if k in TYPE_RATE else "—"])
    if rows:
        print_table(["类型", "合同数", "合同金额", "不含税", "税额", "一般税率"], rows)

    print(f"\n三、条款检查：✘ {t['✘']} 条，⚠ {t['⚠']} 条，· {t['·']} 条")
    for p in res["problems"][:12]:
        where = f"第 {p['row']} 行" if p["row"] else "汇总"
        print(f"  {p['lv']} {where} {p['ct'] or '—'}　{p['what']}")
    if len(res["problems"]) > 12:
        print(f"  （还有 {len(res['problems']) - 12} 条，见问题清单.xlsx）")
    if not res["problems"]:
        print("  没发现问题。")


# ---------- 命令 ----------

def load_book(a):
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
            raise hk.UserError("没找到合同条款表：表头里至少要有「合同号」「金额」两列")
        name, rows = best[1]
    hrow, cols, sc = find_header(rows)
    if hrow is None:
        raise hk.UserError(f"「{name}」里没找到合同表头：至少要有「合同号」「金额」，"
                           "表头放在前几行，别合并单元格")
    return f, name, rows, hrow, cols


def parse_tol(v):
    try:
        tol = Decimal(str(v))
    except (InvalidOperation, ValueError):
        raise hk.UserError(f"--tolerance 要写数字（默认 0.01 元）：{v}")
    if tol < 0:
        raise hk.UserError("--tolerance 不能是负数")
    return tol


def cmd_review(a):
    tol = parse_tol(a.tolerance)
    f, sheet, rows, hrow, cols = load_book(a)
    recs = parse_rows(rows, hrow, cols)
    if not recs:
        raise hk.UserError(f"「{sheet}」里只有表头，没有合同条款；先跑 sample 看看表该怎么填")
    res = analyze(recs, tol)

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    x1 = hk.new_path(out_dir / "条款审查表.xlsx")
    x2 = hk.new_path(out_dir / "问题清单.xlsx")
    x3 = hk.new_path(out_dir / "汇总.xlsx")
    meta = {
        "tolerance": tol,
        "note": (f"数据来源：{f.name}（工作表「{sheet}」）；税率按合同类型一般口径；"
                 f"节点合计容差 {tol} 元。不是税务意见，以主管机关最新口径为准。"),
    }
    build_review(x1, res, meta)
    build_issues(x2, res, meta)
    build_summary(x3, res, meta)

    print(f"读表：{f.name}（工作表「{sheet}」）")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(COL_NAME[r] for r in ORDER if r in cols))
    build_overview(res, meta)
    print("\n已生成：")
    print(f"  {x1}")
    print("    逐条价税分离、税率判断、发票判断、节点占比和提示")
    print(f"  {x2}")
    print("    问题清单 + 按级别统计 + 按字段统计")
    print(f"  {x3}")
    print("    按合同、按类型的金额和税额汇总")
    print("\n税率按合同类型的一般口径核对；简易计税、小规模、免税要人工确认。"
          "改过表之后重新跑，同名文件不覆盖，会自动加 _2。")
    return 0


def cmd_check(a):
    tol = parse_tol(a.tolerance)
    if not a.file:
        return self_check()
    f, sheet, rows, hrow, cols = load_book(a)
    recs = parse_rows(rows, hrow, cols)
    if not recs:
        raise hk.UserError(f"「{sheet}」里只有表头，没有合同条款")
    res = analyze(recs, tol)
    t = res["totals"]
    print(f"体检：{f.name}（工作表「{sheet}」）")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(COL_NAME[r] for r in ORDER if r in cols))
    print(f"合同 {t['contracts']} 份、{t['rows']} 行；问题 ✘ {t['✘']}、⚠ {t['⚠']}、· {t['·']}")
    if not res["problems"]:
        print("\n没查出问题。")
        return 0
    print()
    for p in res["problems"]:
        where = f"第 {p['row']} 行" if p["row"] else "汇总"
        print(f"{p['lv']} {where} {p['ct'] or '—'}　[{p['field']}] {p['what']}")
        print(f"    怎么改：{p['fix']}")
    need = [p["what"] for p in res["problems"] if p["lv"] == "✘"]
    if need:
        print(f"\n先改 {len(need)} 条 ✘ 的，改完重跑 review 出表。")
    else:
        print("\n没有 ✘ 的硬伤；⚠ 的条款按合同原件再核一遍。")
    return 0


def self_check():
    """内置小例子自检：价税分离、税率核对、节点合计、缺项、重复算得对不对"""
    print("内置例子自检（合同涉税条款审查）")
    fails = []
    dm = Decimal

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    def T(row, ct, ctype, amount, incl, rate, invoice="专票", node="全款",
          node_amt=None, penalty="违约金按合同总额 5%，含税并由违约方开票",
          a="甲公司", b="乙公司"):
        key, raw = parse_type(ctype)
        return {"row": row, "ct": ct, "ctype": key, "ctype_raw": raw,
                "amount": None if amount is None else dm(str(amount)),
                "incl": incl,
                "rate": None if rate is None else dm(str(rate)),
                "invoice": invoice, "invoice_kind": parse_invoice(invoice),
                "node": node,
                "node_amt": None if node_amt is None else dm(str(node_amt)),
                "penalty": penalty, "party_a": a, "party_b": b}

    print("\n例子 1：含税 113,000、13% → 不含税 100,000、税额 13,000")
    net, tax, gross = split_tax(dm("113000"), dm("13"), True)
    ok(net == dm("100000.00"), f"不含税 = 113000 ÷ 1.13 = {net}（应 100000.00）")
    ok(tax == dm("13000.00"), f"税额 = 113000 − 100000 = {tax}（应 13000.00）")
    ok(net + tax == gross == dm("113000.00"), "不含税 + 税额 = 含税")

    print("\n例子 2：不含税 100,000、6% → 税额 6,000、含税 106,000")
    net, tax, gross = split_tax(dm("100000"), dm("6"), False)
    ok(tax == dm("6000.00"), f"税额 = 100000 × 6% = {tax}（应 6000.00）")
    ok(gross == dm("106000.00"), f"含税 = 100000 × 1.06 = {gross}（应 106000.00）")

    print("\n例子 3：税率按类型核对（货物 13%、服务 6%、建筑 9%、租赁 9%、运输 9%）")
    r = analyze([T(4, "A1", "货物", 113000, True, 13)], dm("0.01"))
    ok(r["problems"] == [], "货物 13% → 没问题")
    r = analyze([T(4, "A2", "货物", 109000, True, 9)], dm("0.01"))
    ok(any("税率不符" in p["what"] for p in r["problems"]), "货物 9% → 税率不符")
    r = analyze([T(4, "A3", "建筑", 200000, True, 9)], dm("0.01"))
    ok(not any("税率不符" in p["what"] for p in r["problems"]), "建筑 9% → 通过")
    r = analyze([T(4, "A4", "运输", 30000, True, 9)], dm("0.01"))
    ok(not any("税率不符" in p["what"] for p in r["problems"]), "运输 9% → 通过")
    r = analyze([T(4, "A5", "服务", 10600, True, 6)], dm("0.01"))
    ok(not any("税率不符" in p["what"] for p in r["problems"]), "服务 6% → 通过")
    r = analyze([T(4, "A6", "租赁", 50000, True, 5)], dm("0.01"))
    ok(not any("税率不符" in p["what"] for p in r["problems"]),
       "租赁 5% → 不算不符，另标不动产租赁/简易计税")
    ok(any("不动产租赁" in p["what"] for p in r["problems"]), "租赁 5% 有「不动产租赁」标注")

    print("\n例子 4：税率为 0、越界")
    r = analyze([T(4, "B1", "服务", 10600, True, 0)], dm("0.01"))
    ok(any("税率为 0" in p["what"] for p in r["problems"]), "税率 0 → 报 ✘ 税率为 0")
    r = analyze([T(4, "B2", "货物", 30000, True, 20)], dm("0.01"))
    ok(any("税率越界" in p["what"] for p in r["problems"]), "税率 20% → 报 ✘ 越界")

    print("\n例子 5：付款节点合计 60,000 + 30,000 ≠ 合同 100,000")
    r = analyze([T(4, "C1", "服务", 100000, False, 6, node="首付", node_amt=60000),
                 T(5, "C1", "服务", 100000, False, 6, node="尾款", node_amt=30000)], dm("0.01"))
    ok(any("节点合计不符" in p["what"] for p in r["problems"]), "节点合计 90,000 ≠ 100,000 → 报 ✘")
    r = analyze([T(4, "C2", "服务", 100000, False, 6, node="首付", node_amt=60000),
                 T(5, "C2", "服务", 100000, False, 6, node="尾款", node_amt=40000)], dm("0.01"))
    ok(not any("节点合计不符" in p["what"] for p in r["problems"]), "60,000 + 40,000 = 100,000 → 通过")

    print("\n例子 6：缺项（含税未写、发票缺失、违约金无约定、甲乙方空）")
    r = analyze([T(4, "D1", "货物", 11300, None, 13, invoice="", penalty="", a="", b="")], dm("0.01"))
    whats = " ".join(p["what"] for p in r["problems"])
    ok("含税未写" in whats, "含税否空 → 含税未写")
    ok("发票缺失" in whats, "发票类型空 → 发票缺失")
    ok("违约金无约定" in whats, "违约金空 → 违约金无约定")
    ok("甲方为空" in whats and "乙方为空" in whats, "甲乙方空 → 甲方为空、乙方为空")
    r = analyze([T(4, "D2", "货物", 11300, True, 13, penalty="违约方按总额 5% 赔偿")], dm("0.01"))
    ok(any("没写税费承担" in p["what"] for p in r["problems"]), "违约金没写税 → 提示税费承担")
    r = analyze([T(4, "D3", "货物", 11300, True, 13)], dm("0.01"))
    ok(not any(p["field"] == "违约金" for p in r["problems"]), "违约金写了含税和开票 → 通过")

    print("\n例子 7：合同号重复（同一合同同一节点两行）")
    r = analyze([T(4, "E1", "货物", 22600, True, 13, node="全款", node_amt=11300),
                 T(5, "E1", "货物", 22600, True, 13, node="全款", node_amt=11300)], dm("0.01"))
    ok(any("合同号重复" in p["what"] for p in r["problems"]), "同号同节点两行 → 报 ✘ 合同号重复")
    ok(r["totals"]["contracts"] == 1, "合同数按合同号去重 = 1")

    print("\n例子 8：合同类型认不出")
    r = analyze([T(4, "F1", "其他", 20000, True, 13)], dm("0.01"))
    ok(any("合同类型不认识" in p["what"] for p in r["problems"]), "类型「其他」→ 报 ⚠")
    ok(not any("税率不符" in p["what"] for p in r["problems"]), "类型认不出时不硬套税率")

    print("\n例子 9：汇总不重复计数（同一合同三个节点）")
    r = analyze([T(4, "G1", "货物", 113000, True, 13, node="预付", node_amt=33900),
                 T(5, "G1", "货物", 113000, True, 13, node="到货", node_amt=67800),
                 T(6, "G1", "货物", 113000, True, 13, node="质保", node_amt=11300)], dm("0.01"))
    ok(r["totals"]["amount"] == dm("113000.00"),
       f"合同金额只算一次 = {r['totals']['amount']}（应 113000.00）")
    ok(r["totals"]["tax"] == dm("13000.00"), f"税额 = {r['totals']['tax']}（应 13000.00）")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：价税分离、五类税率、租赁 5% 标注、税率为 0/越界、节点合计、"
          "缺项、合同号重复、汇总去重都对。")
    return 0


SAMPLE_ROWS = [
    # (合同号, 类型, 金额, 含税否, 税率, 发票, 节点, 节点金额, 违约金, 甲方, 乙方)
    ("HT-2026-001", "货物", 113000, "是", 13, "专票", "预付款", 33900,
     "逾期按合同总额 5% 计，含税并开具发票", "甲公司", "乙商贸"),
    ("HT-2026-001", "货物", 113000, "是", 13, "专票", "到货款", 67800,
     "逾期按合同总额 5% 计，含税并开具发票", "甲公司", "乙商贸"),
    ("HT-2026-001", "货物", 113000, "是", 13, "专票", "质保金", 11300,
     "逾期按合同总额 5% 计，含税并开具发票", "甲公司", "乙商贸"),
    ("HT-2026-002", "服务", 106000, "否", 6, "普票", "首付款", 31800,
     "按合同总额 5% 计", "丙公司", "丁服务"),
    ("HT-2026-002", "服务", 106000, "否", 6, "普票", "验收款", 63600,
     "按合同总额 5% 计", "丙公司", "丁服务"),
    ("HT-2026-002", "服务", 106000, "否", 6, "普票", "尾款", 10600,
     "按合同总额 5% 计", "丙公司", "丁服务"),
    ("HT-2026-003", "建筑", 200000, "是", 9, "专票", "开工款", 60000,
     "按日万分之五，含税", "戊建设", "己建筑"),
    ("HT-2026-003", "建筑", 200000, "是", 9, "专票", "进度款", 100000,
     "按日万分之五，含税", "戊建设", "己建筑"),
    ("HT-2026-003", "建筑", 200000, "是", 9, "专票", "结算款", 30000,
     "按日万分之五，含税", "戊建设", "己建筑"),
    ("HT-2026-004", "租赁", 50000, "是", 5, "专票", "全款", 50000,
     "按月租 1%，含税", "庚公司", "辛物业"),
    ("HT-2026-005", "运输", 30000, "", 9, "普票", "全款", 30000,
     "按运价 10%，含税", "", "壬物流"),
    ("HT-2026-006", "货物", 56500, "是", 9, "专票", "全款", 56500,
     "含税，违约方开票", "癸公司", "子贸易"),
    ("HT-2026-007", "货物", 22600, "是", 13, "普票", "全款", 11300,
     "含税", "丑公司", "寅商贸"),
    ("HT-2026-007", "货物", 22600, "是", 13, "普票", "全款", 11300,
     "含税", "丑公司", "寅商贸"),
    ("HT-2026-008", "服务", 60000, "否", 6, "", "全款", 60000,
     "", "卯公司", "辰咨询"),
    ("HT-2026-009", "服务", 10600, "是", 0, "专票", "全款", 10600,
     "含税", "巳公司", "午服务"),
    ("HT-2026-010", "货物", 113000, "是", 13, "专票", "全款", 113000,
     "总额 5%，含税并开票", "", ""),
    ("HT-2026-011", "技术服务", 50000, "否", 9, "专票", "全款", 50000,
     "含税", "未公司", "申技术"),
    ("HT-2026-012", "其他", 20000, "是", 13, "专票", "全款", 20000,
     "含税", "酉公司", "戌商贸"),
    ("HT-2026-013", "货物", 30000, "是", 20, "专票", "全款", 30000,
     "含税", "亥公司", "甲一贸易"),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "合同条款.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "合同条款.xlsx"
    out = hk.new_path(out)

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    wb = Workbook()
    ws = wb.active
    ws.title = "合同条款"
    ws["A1"] = "合同条款表（示例，公司名都是编的）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["合同号", "合同类型", "金额", "含税否", "税率%", "发票类型", "付款节点",
            "各节点金额", "违约金", "甲方", "乙方"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(SAMPLE_ROWS, 4):
        for j, v in enumerate(r, 1):
            ws.cell(i, j, v)
    for j, w in enumerate([15, 10, 12, 8, 8, 9, 11, 12, 36, 12, 12], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("说明")
    ws2["A1"] = "这份示例故意留了这些情况"
    ws2["A1"].font = Font(bold=True, size=12)
    lines = [
        "13 份合同、20 行，按付款节点拆行；同一合同号的多行合同金额只算一次。",
        "HT-2026-001：113,000 含税 13%，拆成 33,900 + 67,800 + 11,300，节点合计正好 113,000。",
        "HT-2026-002：106,000 不含税 6%，违约金只写比例、没写税费承担。",
        "HT-2026-003：节点合计 60,000 + 100,000 + 30,000 = 190,000，比合同金额 200,000 少 10,000。",
        "HT-2026-004：租赁按 5%，会提示确认不动产租赁或简易计税。",
        "HT-2026-005：含税否空着、甲方空着。",
        "HT-2026-006：货物写了 9%，和一般税率 13% 不符。",
        "HT-2026-007：同一合同同一节点登记两次，合同号重复。",
        "HT-2026-008：发票类型空、违约金空。",
        "HT-2026-009：服务税率写成 0。",
        "HT-2026-010：甲乙方都空着。",
        "HT-2026-011：类型写「技术服务」，按服务 6% 核对，表里写 9%。",
        "HT-2026-012：类型「其他」认不出。",
        "HT-2026-013：税率写 20%，越界。",
        "跑 review 合同条款.xlsx 看问题清单；跑 check 合同条款.xlsx 只体检不出表。",
    ]
    for i, t in enumerate(lines, 3):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 84

    wb.save(str(out))
    print(f"已存：{out}（合同条款 20 行、13 份合同 + 说明）")
    print("故意留的：含税未写、税率不符、节点合计不符、发票缺失、违约金无约定、"
          "甲乙方空、合同号重复、税率 0/越界、类型认不出。")
    print("\n接着跑：review 合同条款.xlsx")
    print("　　　　check 合同条款.xlsx　（只体检，不出表）")
    print("　　　　check　（内置例子自检）")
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
    p = argparse.ArgumentParser(prog="csfw.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("review", help="审查合同条款，出条款审查表、问题清单、汇总三份 Excel")
    c.add_argument("file", help="合同条款表（xlsx/csv）")
    c.add_argument("--sheet", help="合同条款在 Excel 的第几张表")
    c.add_argument("--tolerance", default="0.01",
                   help="节点合计和合同金额的容差（元），默认 0.01")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="不带文件=内置例子自检；带文件=给合同表做体检")
    c.add_argument("file", nargs="?", help="合同条款表（xlsx/csv）；不写就自检")
    c.add_argument("--sheet", help="合同条款在 Excel 的第几张表")
    c.add_argument("--tolerance", default="0.01", help="节点合计容差（元），默认 0.01")

    c = s.add_parser("sample", help="造示例：13 份合同 20 行，含税率、节点、发票、违约问题")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    return hk.run(p, {"review": cmd_review, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
