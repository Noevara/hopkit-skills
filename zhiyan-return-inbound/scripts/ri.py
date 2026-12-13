"""退货入库质检：读退货记录（退货单号、原订单号、客户、商品编码、商品名、退货数量、到货数量、
单价、退货原因、到货日、质检日、质检结果 可二次销售/残次/报废、处理方式 退款/换货/维修、退款金额），
算可售率、残次率、报废率、未质检占比、原因分布、处理方式分布，按商品和客户汇总数量和金额；
查到货超过 3 天未质检、到货数量和退货数量不符、退款超过退货数量×单价、退货单号重复、
同一订单多次退货、日期倒挂。出退货质检台账、原因与商品分析、异常清单三个 Excel。
全部在本机算，不联网、不调模型。"""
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

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("退货质检只按表里的记录算：可售率、残次率、报废率都以到货数量为分母，质检结论以记录为准；"
            "金额是账面数，实际退款和换货还要走售后审批。")

CENT = Decimal("0.01")
SLA_DAYS = 3  # 到货后多少天内要质检完

# ---------- 表头 ----------

RET_ALIASES = {
    "rno": ("退货单号", "退货单编号", "退货编号", "退单号", "售后单号", "退货号", "退换单号", "单号"),
    "order": ("原订单号", "原单号", "原始订单号", "原交易订单号", "订单号", "来源订单号"),
    "cust": ("客户", "客户名称", "客户名", "买家", "买家昵称", "店铺", "购方", "经销商"),
    "sku": ("商品编码", "商品代码", "商品编号", "sku", "货号", "编码", "物料编码"),
    "pname": ("商品名", "商品名称", "品名", "商品", "产品名称", "名称"),
    "qty": ("退货数量", "退货件数", "退件数", "申请数量", "退货数", "数量"),
    "recv": ("到货数量", "实到数量", "入库数量", "收货数量", "实际到货", "实收数量"),
    "price": ("单价", "商品单价", "售价", "单价元", "单价(元)", "销售单价"),
    "reason": ("退货原因", "退货理由", "退因", "原因", "售后原因"),
    "arrive": ("到货日", "到货日期", "入库日", "入库日期", "收货日期", "签收日", "签收日期"),
    "check": ("质检日", "质检日期", "检验日", "检验日期", "验货日", "验货日期", "检查日期"),
    "result": ("质检结果", "质检结论", "检验结果", "检验结论", "质检", "验货结果"),
    "handle": ("处理方式", "处理办法", "处置方式", "解决方案", "处理", "售后处理"),
    "refund": ("退款金额", "退款额", "退款", "退金额", "实退金额", "退给客户金额"),
}
RET_ORDER = ["rno", "order", "cust", "sku", "pname", "qty", "recv", "price",
             "reason", "arrive", "check", "result", "handle", "refund"]
RET_NAME = {"rno": "退货单号", "order": "原订单号", "cust": "客户", "sku": "商品编码",
            "pname": "商品名", "qty": "退货数量", "recv": "到货数量", "price": "单价",
            "reason": "退货原因", "arrive": "到货日", "check": "质检日", "result": "质检结果",
            "handle": "处理方式", "refund": "退款金额"}

RES_SELL = ("可二次销售", "可二次销售品", "可再售", "二次销售", "可售", "可销", "良品", "正品",
            "完好", "正常", "可上架", "上架")
RES_DEFECT = ("残次品", "残次", "瑕疵品", "瑕疵", "次品", "残品", "微瑕", "轻微损坏", "可修")
RES_SCRAP = ("报废", "报损", "销毁", "全损", "损毁", "不可用", "废弃", "不能卖")

H_REFUND = ("退货退款", "仅退款", "部分退款", "全额退款", "退钱", "退款")
H_EXCH = ("换新", "换货", "补发", "重发", "替换")
H_REPAIR = ("维修", "修理", "返修", "修复")

RES_LABEL = {"sell": "可二次销售", "defect": "残次", "scrap": "报废"}
HANDLE_LABEL = {"refund": "退款", "exch": "换货", "repair": "维修"}

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
EXCEL_EPOCH = date(1899, 12, 30)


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


def score_table(cols):
    if "rno" not in cols or not (("qty" in cols) or ("recv" in cols)):
        return -1
    return (len(cols) + (2 if "recv" in cols else 0) + (2 if "result" in cols else 0)
            + (2 if "arrive" in cols else 0) + (2 if "sku" in cols else 0)
            + (1 if "cust" in cols else 0) + (1 if "reason" in cols else 0)
            + (1 if "refund" in cols else 0) + (1 if "handle" in cols else 0))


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


# ---------- 日期、金额 ----------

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


def to_dec(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, Decimal):
        return v
    if isinstance(v, (int, float)):
        return Decimal(str(v))
    s = str(v).strip()
    for ch in ("￥", "¥", "元", "RMB", "rmb", ",", "，", " ", "　"):
        s = s.replace(ch, "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--"):
        return None
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    try:
        x = Decimal(s)
    except InvalidOperation:
        return None
    return -x if neg else x


def q(x):
    return (x if isinstance(x, Decimal) else Decimal(str(x))).quantize(CENT, rounding=ROUND_HALF_UP)


def dsum(xs):
    return q(sum(xs, Decimal("0")))


def money(x):
    return "—" if x is None else f"{x:,.2f}"


def pct(x):
    return "—" if x is None else f"{x * 100:.2f}%"


def rate(a, b):
    return (a / b) if b else None


def fmt_d(d):
    return "" if d is None else d.isoformat()


def result_kind(v):
    """返回 sell / defect / scrap；空值返回 None；认不出返回 '?'"""
    t = norm(v)
    if not t:
        return None
    # 否定说法先判，否则「不可售」「不良品」会被子串匹配成可售、良品
    if any(k in t for k in ("不可售", "不可二次销售", "不可用", "不能卖", "不能上架", "无法二次销售")):
        return "scrap"
    if "不良" in t:
        return "defect"
    if any(k in t for k in RES_SELL):
        return "sell"
    if any(k in t for k in RES_DEFECT):
        return "defect"
    if any(k in t for k in RES_SCRAP):
        return "scrap"
    return "?"


def handle_kind(v):
    t = norm(v)
    if not t:
        return None
    if any(k in t for k in H_REFUND):
        return "refund"
    if any(k in t for k in H_EXCH):
        return "exch"
    if any(k in t for k in H_REPAIR):
        return "repair"
    return "?"


# ---------- 解析 ----------

def parse_rows(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        if sum(1 for v in row if str(v if v is not None else "").strip()) <= 1:
            continue  # 合并单元格写的说明行，只有一个值
        rno = str(g("rno") or "").strip()
        if rno.startswith(("合计", "小计", "总计")):
            continue
        out.append({
            "row": i + 1, "rno": rno,
            "order": str(g("order") or "").strip(),
            "cust": str(g("cust") or "").strip(),
            "sku": str(g("sku") or "").strip(),
            "pname": str(g("pname") or "").strip(),
            "qty": to_dec(g("qty")), "qty_raw": g("qty"),
            "recv": to_dec(g("recv")), "recv_raw": g("recv"),
            "price": to_dec(g("price")), "price_raw": g("price"),
            "reason": str(g("reason") or "").strip(),
            "arrive": parse_date(g("arrive")), "arrive_raw": g("arrive"),
            "check": parse_date(g("check")), "check_raw": g("check"),
            "result_raw": str(g("result") or "").strip(),
            "result_kind": result_kind(g("result")),
            "handle_raw": str(g("handle") or "").strip(),
            "handle_kind": handle_kind(g("handle")),
            "refund": to_dec(g("refund")), "refund_raw": g("refund"),
        })
    return out


# ---------- 计算 ----------

def analyze(rows, today, sla=SLA_DAYS):
    problems = []
    out = [dict(r) for r in rows]

    def add(lv, who, rw, what, fix):
        problems.append({"lv": lv, "who": who, "row": rw, "what": what, "fix": fix})

    seen_rno = {}
    by_order = {}
    for r in out:
        if r["order"]:
            by_order.setdefault(norm(r["order"]), []).append(r)

    for r in out:
        who = r["rno"] or r["sku"] or "记录"
        r["has_warn"] = False

        def bad_here(what, fix):
            add("✘", who, r["row"], what, fix)
            r["cnt"] = False

        def warn_here(what, fix):
            add("⚠", who, r["row"], what, fix)
            r["has_warn"] = True

        def note(what, fix):
            add("·", who, r["row"], what, fix)

        r["cnt"] = True

        # 单号
        if not r["rno"]:
            bad_here("缺退货单号", "退货单号是去重和查进度的钥匙，不能空着；补上售后单号")
        else:
            key = norm(r["rno"])
            if key in seen_rno:
                bad_here(f"退货单号「{r['rno']}」重复（第一次在第 {seen_rno[key]} 行）",
                         "同一张退货单只留一行：重复多半是导表没去重，删掉多出来的那行；"
                         "真的是分两批到货，改成两张不同单号")
            else:
                seen_rno[key] = r["row"]

        # 商品
        if not r["sku"] and not r["pname"]:
            warn_here("商品编码和商品名都没填，归到「未填商品」",
                      "补上商品编码和名称，不然按商品汇总看不出是哪个货")
        elif not r["sku"]:
            warn_here(f"缺商品编码（只有商品名「{r['pname']}」）",
                      "补上编码：同名商品不同规格靠编码区分，只按名称汇总会把它们合成一个")
        elif not r["pname"]:
            note("缺商品名，只有编码", "补上名称，报表上好看，也免得编码改了之后对不上")

        # 数量
        if r["qty"] is None:
            bad_here(f"退货数量认不出（原值：{r['qty_raw'] if r['qty_raw'] is not None else '空'}）",
                     "退货数量只写数字，写 2 别写「两件」")
        elif r["qty"] <= 0:
            bad_here(f"退货数量 {r['qty']}，不是正数", "退货数量必须大于 0；撤销的退货单整行删掉")
        if r["recv"] is None:
            r["recv"] = Decimal("0")
            warn_here("到货数量没填，按 0 算（还没到货？）",
                      "货到了就填实际入库件数；确实没到货的，等到了再跑")
        elif r["recv"] < 0:
            bad_here(f"到货数量 {r['recv']}，负数", "到货数量写正数，没到货填 0")
        elif r["qty"] is not None and r["qty"] > 0 and r["recv"] != r["qty"]:
            diff = r["recv"] - r["qty"]
            if diff < 0:
                warn_here(f"到货 {r['recv']} 件，比退货数量 {r['qty']} 少 {-diff} 件",
                          "运输丢了、客户少寄、还是漏扫了？少到货的要跟快递和客户核实，"
                          "退款按实际到货数量算；确认丢失就让快递赔付")
            else:
                warn_here(f"到货 {r['recv']} 件，比退货数量 {r['qty']} 多 {diff} 件",
                          "多到的件数核对是不是同一单分两次寄、或者扫重了；"
                          "多出来的不计入退款，但要入库登记")
        if r["qty"] is not None and r["recv"] is not None and r["recv"] > r["qty"] * 3 \
                and r["qty"] > 0:
            warn_here(f"到货数量 {r['recv']} 是退货数量 {r['qty']} 的 3 倍以上",
                      "多半是数量列抄错位了，核对一下")

        # 单价、货值
        if r["price"] is None:
            bad_here(f"单价认不出（原值：{r['price_raw'] if r['price_raw'] is not None else '空'}）",
                     "单价只写数字；没有单价算不出货值，也判断不了退款有没有超")
        elif r["price"] <= 0:
            bad_here(f"单价 {r['price']}，不是正数", "单价必须大于 0；赠品退货运费另算，单价别写 0")
        r["goods"] = None
        if r["qty"] is not None and r["qty"] > 0 and r["price"] is not None and r["price"] > 0:
            r["goods"] = q(r["qty"] * r["price"])

        # 退款
        if r["refund"] is None:
            r["refund"] = Decimal("0")
            note("退款金额空着，按 0 算", "换货、维修不退款就填 0，别留空；留空和 0 在对账时看不出区别")
        elif r["refund"] < 0:
            bad_here(f"退款金额 {money(r['refund'])}，负数", "退款写正数；冲减用负数要在备注里说清楚")
        if r["goods"] is not None and r["refund"] > r["goods"]:
            warn_here(f"退款 {money(r['refund'])} 超过按退货数量 × 单价算的货值 {money(r['goods'])}",
                      f"多退 {money(r['refund'] - r['goods'])}：核对是不是把运费、补偿、"
                      "或者别的订单的退款一起退进去了；确实该退这么多的，在退款单上写明原因")
        if r["handle_kind"] in ("exch", "repair") and r["refund"] > 0:
            warn_here(f"处理方式是{HANDLE_LABEL[r['handle_kind']]}，但退了 {money(r['refund'])}",
                      "换货、维修一般不退款；如果是补差价或者先退后换，在备注里写清楚")

        # 日期
        if r["arrive"] is None:
            warn_here(f"到货日认不出（原值：{r['arrive_raw'] if r['arrive_raw'] is not None else '空'}）",
                      "改成 2026-12-03、2026/12/3 或 Excel 日期；没有到货日就算不出质检超时")
        if r["check"] is not None and r["arrive"] is not None and r["check"] < r["arrive"]:
            warn_here(f"日期倒挂：质检日 {fmt_d(r['check'])} 早于到货日 {fmt_d(r['arrive'])}",
                      "质检不可能在到货之前：核对两个日期是不是填反了，或者抄成了下单日")
        if r["arrive"] is not None and r["arrive"] > today:
            warn_here(f"到货日 {fmt_d(r['arrive'])} 在今天之后", "到货日写的是未来日期，核对一下")
        if r["check"] is not None and r["check"] > today:
            warn_here(f"质检日 {fmt_d(r['check'])} 在今天之后", "质检日写的是未来日期，核对一下")

        # 质检
        rk = r["result_kind"]
        if rk == "?":
            bad_here(f"质检结果「{r['result_raw']}」认不出",
                     "只能写三档：可二次销售、残次、报废（可售、次品、报损这些写法也认）；"
                     "还没质检的整格留空，别写「待定」")
        elif rk is None and r["check"] is not None:
            warn_here(f"填了质检日 {fmt_d(r['check'])}，但质检结果空着",
                      "补上结论：可二次销售、残次、报废三选一")
        elif rk is not None and r["check"] is None:
            warn_here(f"质检结果是{HANDLE_LABEL.get(rk, RES_LABEL[rk])}，但质检日空着",
                      "补上质检日期；出可售率时要用它算质检时长")

        r["days_pending"] = None
        r["qc_days"] = None
        if r["arrive"] is not None and r["check"] is None and rk is None:
            r["days_pending"] = (today - r["arrive"]).days
            if r["days_pending"] > sla:
                warn_here(f"到货 {r['days_pending']} 天还没质检（超过 {sla} 天）",
                          "货压在库房既占地方又占资金：今天排质检，"
                          "结果出来才能定是卖、是修、还是报废")
        if r["arrive"] is not None and r["check"] is not None and r["check"] >= r["arrive"]:
            r["qc_days"] = (r["check"] - r["arrive"]).days
            if r["qc_days"] > sla:
                warn_here(f"质检用了 {r['qc_days']} 天（到货 {fmt_d(r['arrive'])}、"
                          f"质检 {fmt_d(r['check'])}，超过 {sla} 天）",
                          "超过约定时限的，查是货没到齐还是在排队；长期超时要加质检人手")

        # 处理方式
        hk_ = r["handle_kind"]
        if hk_ == "?":
            warn_here(f"处理方式「{r['handle_raw']}」认不出",
                      "只能写 退款、换货、维修（退钱、换新、返修这些写法也认）")
        elif hk_ is None:
            if rk is not None:
                warn_here("质检结果有了，但处理方式没填",
                          "退货总得有个去处：按质检结果定 退款 / 换货 / 维修，"
                          "可二次销售的多半退款或换货，报废物只能退款或索赔")
        elif rk is None:
            warn_here(f"填了处理方式（{HANDLE_LABEL[hk_]}），但质检结果空着",
                      "先出质检结论再定处理方式：没质检就答应退款，容易退多了")
        elif rk == "scrap" and hk_ in ("exch", "repair"):
            warn_here(f"质检结果是报废，处理方式却是{HANDLE_LABEL[hk_]}",
                      "报废的货修不回来也换不出：要么改成退款，要么核对质检结论是不是判重了")

        # 同一订单多次退货
        if r["order"]:
            sibs = by_order.get(norm(r["order"]), [])
            if len(sibs) > 1:
                others = "、".join(f"第{x['row']}行" for x in sibs if x is not r)
                warn_here(f"原订单「{r['order']}」退了 {len(sibs)} 次（还有{others}）",
                          "拆开发货、换货后再退都会这样：核对是不是同一批货重复登记，"
                          "重复的删掉；确实多次退货的，退款合计别超过原订单金额")

        r["note"] = ""
        if not r["cnt"]:
            r["note"] = "有 ✘ 问题，未计入合计，先修数据再跑"
        elif r["has_warn"]:
            r["note"] = "有 ⚠ 提醒，已计入合计"

    counted = [r for r in out if r["cnt"]]
    total = {
        "orders": len(counted),
        "qty": dsum(r["qty"] for r in counted if r["qty"] is not None),
        "recv": dsum(r["recv"] for r in counted),
        "goods": dsum(r["goods"] for r in counted if r["goods"] is not None),
        "refund": dsum(r["refund"] for r in counted),
        "sell": dsum(r["recv"] for r in counted if r["result_kind"] == "sell"),
        "defect": dsum(r["recv"] for r in counted if r["result_kind"] == "defect"),
        "scrap": dsum(r["recv"] for r in counted if r["result_kind"] == "scrap"),
        "unchecked": dsum(r["recv"] for r in counted if r["result_kind"] is None),
    }
    total["diff"] = q(total["goods"] - total["refund"])
    total["sell_rate"] = rate(total["sell"], total["recv"])
    total["defect_rate"] = rate(total["defect"], total["recv"])
    total["scrap_rate"] = rate(total["scrap"], total["recv"])
    total["unchecked_rate"] = rate(total["unchecked"], total["recv"])
    total["refund_rate"] = rate(total["refund"], total["goods"])
    total["pending"] = sum(1 for r in counted if r["result_kind"] is None)
    total["overdue"] = sum(1 for r in counted
                           if r["days_pending"] is not None and r["days_pending"] > sla)
    total["qc_avg"] = (dsum(r["qc_days"] for r in counted if r["qc_days"] is not None)
                       / sum(1 for r in counted if r["qc_days"] is not None)
                       if any(r["qc_days"] is not None for r in counted) else None)

    def bucket(recs):
        b = {"orders": len(recs), "qty": dsum(r["qty"] for r in recs if r["qty"] is not None),
             "recv": dsum(r["recv"] for r in recs),
             "sell": dsum(r["recv"] for r in recs if r["result_kind"] == "sell"),
             "defect": dsum(r["recv"] for r in recs if r["result_kind"] == "defect"),
             "scrap": dsum(r["recv"] for r in recs if r["result_kind"] == "scrap"),
             "unchecked": dsum(r["recv"] for r in recs if r["result_kind"] is None),
             "goods": dsum(r["goods"] for r in recs if r["goods"] is not None),
             "refund": dsum(r["refund"] for r in recs)}
        b["sell_rate"] = rate(b["sell"], b["recv"])
        b["defect_rate"] = rate(b["defect"], b["recv"])
        b["scrap_rate"] = rate(b["scrap"], b["recv"])
        b["refund_rate"] = rate(b["refund"], b["goods"])
        return b

    # 按商品
    by_sku = {}
    for r in counted:
        key = r["sku"] or r["pname"] or "（未填商品）"
        by_sku.setdefault(key, {"sku": r["sku"], "pname": r["pname"], "recs": []})["recs"].append(r)
    by_sku_out = []
    for key, d in by_sku.items():
        b = bucket(d["recs"])
        b["sku"] = d["sku"] or "（未填）"
        b["pname"] = d["pname"] or "（未填商品名）"
        b["price"] = next((x["price"] for x in d["recs"] if x["price"] is not None), None)
        by_sku_out.append(b)
    by_sku_out.sort(key=lambda x: (-x["refund"], -x["recv"], x["sku"]))

    # 按客户
    by_cust = {}
    for r in counted:
        key = r["cust"] or "（未填客户）"
        by_cust.setdefault(key, {"cust": key, "recs": []})["recs"].append(r)
    by_cust_out = []
    for key, d in by_cust.items():
        b = bucket(d["recs"])
        b["cust"] = key
        b["orig_orders"] = len({norm(x["order"]) for x in d["recs"] if x["order"]})
        b["share"] = rate(b["refund"], total["refund"])
        by_cust_out.append(b)
    by_cust_out.sort(key=lambda x: (-x["refund"], -x["recv"], x["cust"]))

    # 按原因
    by_reason = {}
    for r in counted:
        key = r["reason"] or "（未填原因）"
        by_reason.setdefault(key, {"reason": key, "recs": []})["recs"].append(r)
    by_reason_out = []
    for key, d in by_reason.items():
        b = bucket(d["recs"])
        b["reason"] = key
        b["share_qty"] = rate(b["recv"], total["recv"])
        b["share_refund"] = rate(b["refund"], total["refund"])
        by_reason_out.append(b)
    by_reason_out.sort(key=lambda x: (-x["refund"], -x["recv"], x["reason"]))

    # 按处理方式
    by_handle = {}
    for r in counted:
        key = HANDLE_LABEL.get(r["handle_kind"]) or ("（未填）" if r["handle_kind"] is None else "（认不出）")
        by_handle.setdefault(key, {"handle": key, "recs": []})["recs"].append(r)
    by_handle_out = []
    for key, d in by_handle.items():
        b = bucket(d["recs"])
        b["handle"] = key
        b["share"] = rate(b["refund"], total["refund"])
        by_handle_out.append(b)
    by_handle_out.sort(key=lambda x: (-x["orders"], x["handle"]))

    order = {"✘": 0, "⚠": 1, "·": 2}
    problems.sort(key=lambda p: (order[p["lv"]], p["row"] or 0))
    return {"rows": out, "problems": problems, "total": total, "by_sku": by_sku_out,
            "by_cust": by_cust_out, "by_reason": by_reason_out, "by_handle": by_handle_out,
            "today": today, "sla": sla, "skipped": [r for r in out if not r["cnt"]]}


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


# ---------- Excel ----------

def build_ledger_xlsx(out, res, meta):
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

    wb = Workbook()
    ws = wb.active
    ws.title = "质检明细"
    ws.append(["退货入库质检台账"])
    ws["A1"].font = Font(bold=True, size=13)
    ws.append([meta["note"]])
    head = ["序号", "退货单号", "原订单号", "客户", "商品编码", "商品名", "退货数量", "到货数量",
            "单价", "货值", "退款金额", "货值−退款", "退货原因", "到货日", "质检日",
            "质检结果", "处理方式", "质检天数", "待质检天数", "计入", "备注"]
    ws.append(head)
    _style(ws, 3, len(head), head_fill, center, box)
    r0 = 4
    for i, r in enumerate(res["rows"], 1):
        ws.append([i, r["rno"], r["order"], r["cust"], r["sku"], r["pname"],
                   float(r["qty"]) if r["qty"] is not None else None,
                   float(r["recv"]) if r["recv"] is not None else None,
                   float(r["price"]) if r["price"] is not None else None,
                   float(r["goods"]) if r["goods"] is not None else None,
                   float(r["refund"]),
                   float(q(r["goods"] - r["refund"])) if r["goods"] is not None else None,
                   r["reason"], fmt_d(r["arrive"]), fmt_d(r["check"]),
                   RES_LABEL.get(r["result_kind"], "") if r["result_kind"] in RES_LABEL else
                   (r["result_raw"] if r["result_raw"] else "未质检"),
                   HANDLE_LABEL.get(r["handle_kind"], "") if r["handle_kind"] in HANDLE_LABEL
                   else (r["handle_raw"] or ""),
                   r["qc_days"] if r["qc_days"] is not None else None,
                   r["days_pending"] if r["days_pending"] is not None else None,
                   "是" if r["cnt"] else "否", r["note"]])
        rr = r0 + i - 1
        for j in range(1, len(head) + 1):
            ws.cell(rr, j).border = box
        for j in (9, 10, 11, 12):
            ws.cell(rr, j).number_format = "#,##0.00"
        for j in (7, 8, 18, 19):
            ws.cell(rr, j).number_format = "0.##"
        if not r["cnt"]:
            for j in range(1, len(head) + 1):
                ws.cell(rr, j).fill = red
        elif r["has_warn"]:
            for j in range(1, len(head) + 1):
                ws.cell(rr, j).fill = yellow
    tot = r0 + len(res["rows"])
    t = res["total"]
    ws.cell(tot, 1, "合计").font = Font(bold=True)
    ws.cell(tot, 2, f"计入 {t['orders']} 单 / 共 {len(res['rows'])} 单").font = Font(bold=True)
    for col, key in ((7, "qty"), (8, "recv"), (10, "goods"), (11, "refund"), (12, "diff")):
        c = ws.cell(tot, col, float(t[key]))
        c.number_format = "#,##0.00"
    for j in range(1, len(head) + 1):
        ws.cell(tot, j).font = Font(bold=True)
        ws.cell(tot, j).fill = green
        ws.cell(tot, j).border = box
    for j, w in enumerate([6, 16, 16, 16, 11, 20, 9, 9, 9, 11, 11, 11, 14, 11, 11, 11, 10, 9, 10, 6, 30], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "F4"

    ws2 = wb.create_sheet("总览")
    rows2 = [
        ("计入单数", f"{t['orders']} 单", f"另有 {len(res['rows']) - t['orders']} 单有 ✘ 问题未计入"),
        ("退货数量合计", money(t["qty"]), "按「退货数量」列加总（客户申请退的件数）"),
        ("到货数量合计", money(t["recv"]), "按「到货数量」列加总（实际入库的件数）；三个率的分母都用它"),
        ("货值合计", money(t["goods"]), "= Σ 退货数量 × 单价"),
        ("退款金额合计", money(t["refund"]), "按「退款金额」列加总"),
        ("货值 − 退款", money(t["diff"]), "= 货值 − 退款：正数是没退给客户的部分（换货、维修、折价）"),
        ("可售率", pct(t["sell_rate"]), f"= 可二次销售 {money(t['sell'])} ÷ 到货 {money(t['recv'])}"),
        ("残次率", pct(t["defect_rate"]), f"= 残次 {money(t['defect'])} ÷ 到货 {money(t['recv'])}"),
        ("报废率", pct(t["scrap_rate"]), f"= 报废 {money(t['scrap'])} ÷ 到货 {money(t['recv'])}"),
        ("未质检占比", pct(t["unchecked_rate"]),
         f"= 未质检 {money(t['unchecked'])} ÷ 到货 {money(t['recv'])}；四个率加起来是 100%"),
        ("退款 ÷ 货值", pct(t["refund_rate"]), "= 退款合计 ÷ 货值合计"),
        ("未质检单数", f"{t['pending']} 单", "质检结果空着的单子，货还在库房等着判"),
        ("超时未质检", f"{t['overdue']} 单", f"到货超过 {res['sla']} 天还没出质检结果"),
        ("平均质检时长", f"{t['qc_avg']:.1f} 天" if t["qc_avg"] is not None else "—",
         "= 已质检单的（质检日 − 到货日）平均，负数（日期倒挂）的不算在内"),
        ("基准日", meta["today"], "超时天数按这一天算；换一天用 --today 指定"),
        ("超时线", f"{res['sla']} 天", "到货后多少天内要质检完；--sla-days 可改"),
    ]
    ws2.append(["指标", "数值", "怎么算"])
    _style(ws2, 1, 3, head_fill, center, box)
    for i, (k, v, note_) in enumerate(rows2, 2):
        ws2.append([k, v, note_])
        ws2.cell(i, 1).font = Font(bold=True)
        for j in (1, 2, 3):
            ws2.cell(i, j).border = box
            ws2.cell(i, j).alignment = Alignment(vertical="top", wrap_text=True)
    for j, w in enumerate([16, 16, 74], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    ws3 = wb.create_sheet("按客户")
    head3 = ["客户", "退货单数", "原订单数", "退货数量", "到货数量", "可二次销售", "残次", "报废",
             "未质检", "可售率", "报废率", "货值", "退款金额", "退款占比", "退款÷货值"]
    ws3.append(head3)
    _style(ws3, 1, len(head3), head_fill, center, box)
    for i, d in enumerate(res["by_cust"], 2):
        ws3.append([d["cust"], d["orders"], d["orig_orders"], float(d["qty"]), float(d["recv"]),
                    float(d["sell"]), float(d["defect"]), float(d["scrap"]), float(d["unchecked"]),
                    float(d["sell_rate"]) if d["sell_rate"] is not None else None,
                    float(d["scrap_rate"]) if d["scrap_rate"] is not None else None,
                    float(d["goods"]), float(d["refund"]),
                    float(d["share"]) if d["share"] is not None else None,
                    float(d["refund_rate"]) if d["refund_rate"] is not None else None])
        for j in range(1, len(head3) + 1):
            ws3.cell(i, j).border = box
        for j in (4, 5, 6, 7, 8, 9, 12, 13):
            ws3.cell(i, j).number_format = "#,##0.00"
        for j in (10, 11, 14, 15):
            ws3.cell(i, j).number_format = "0.00%"
    for j, w in enumerate([18, 9, 9, 9, 9, 10, 8, 8, 8, 9, 9, 12, 12, 9, 10], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w
    ws3.freeze_panes = "B2"

    ws4 = wb.create_sheet("按处理方式")
    head4 = ["处理方式", "退货单数", "退货数量", "到货数量", "可二次销售", "残次", "报废",
             "货值", "退款金额", "退款占比"]
    ws4.append(head4)
    _style(ws4, 1, len(head4), head_fill, center, box)
    for i, d in enumerate(res["by_handle"], 2):
        ws4.append([d["handle"], d["orders"], float(d["qty"]), float(d["recv"]),
                    float(d["sell"]), float(d["defect"]), float(d["scrap"]),
                    float(d["goods"]), float(d["refund"]),
                    float(d["share"]) if d["share"] is not None else None])
        for j in range(1, len(head4) + 1):
            ws4.cell(i, j).border = box
        for j in (3, 4, 5, 6, 7, 8, 9):
            ws4.cell(i, j).number_format = "#,##0.00"
        ws4.cell(i, 10).number_format = "0.00%"
    for j, w in enumerate([12, 9, 9, 9, 10, 8, 8, 12, 12, 9], 1):
        ws4.column_dimensions[get_column_letter(j)].width = w

    ws5 = wb.create_sheet("口径说明")
    lines = [
        ("可售率", "= 可二次销售件数 ÷ 到货件数。判成「可二次销售」的货能重新上架，等于大部分钱收得回来"),
        ("残次率", "= 残次件数 ÷ 到货件数。残次还能修或折价处理，不等于全损"),
        ("报废率", "= 报废件数 ÷ 到货件数。报废是净损失，直接吃掉利润，重点盯这个数"),
        ("未质检占比", "= 质检结果还空着的件数 ÷ 到货件数。四个率加起来正好 100%，好对账"),
        ("分母为什么用到货数量", "到货数量是真正进了库房、能质检的件数。用退货数量当分母，"
                              "少到货的单子会把率算高；到货比退货多的，多出来的件也要算进去"),
        ("货值", "= 退货数量 × 单价。按客户申请退的件数算，因为退款是按申请数量谈的"),
        ("退款 ÷ 货值", "= 退款金额合计 ÷ 货值合计。不到 100% 说明有一部分货是换货、维修或者折价处理的"),
        ("质检时限", "到货日到质检日最多隔 N 天（默认 3 天，--sla-days 可改）。"
                  f"没质检的看到货到今天过了几天，已质检的看两头差几天，超了就提醒"),
        ("有问题不计入", "一行只要有 ✘（缺单号/单号重复/数量认不出或不是正数/单价认不出或不是正数/"
                     "质检结果认不出），就不计入合计；⚠ 只提醒，照常计入"),
        ("不做的事", "不判定货到底还能不能卖（那是质检员的判断）、不算运费赔付费、不算平台佣金和账期"),
    ]
    ws5.append(["项目", "怎么算"])
    _style(ws5, 1, 2, head_fill, center, box)
    for i, (k, v) in enumerate(lines, 2):
        ws5.append([k, v])
        ws5.cell(i, 1).font = Font(bold=True)
        for j in (1, 2):
            ws5.cell(i, j).border = box
            ws5.cell(i, j).alignment = Alignment(vertical="top", wrap_text=True)
    ws5.column_dimensions["A"].width = 20
    ws5.column_dimensions["B"].width = 86
    for i in range(2, 2 + len(lines)):
        ws5.row_dimensions[i].height = 32

    wb.save(str(out))


def build_analysis_xlsx(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    green = PatternFill("solid", fgColor="E2EFDA")
    red = PatternFill("solid", fgColor="FFC7CE")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")

    wb = Workbook()
    ws = wb.active
    ws.title = "按原因"
    ws.append([f"退货原因分布（{meta['today']}，基准：到货 {len(res['rows'])} 单明细）"])
    ws["A1"].font = Font(bold=True, size=13)
    head = ["退货原因", "退货单数", "退货数量", "到货数量", "数量占比", "可二次销售", "残次", "报废",
            "可售率", "报废率", "货值", "退款金额", "退款占比"]
    ws.append(head)
    _style(ws, 2, len(head), head_fill, center, box)
    for i, d in enumerate(res["by_reason"], 3):
        ws.append([d["reason"], d["orders"], float(d["qty"]), float(d["recv"]),
                   float(d["share_qty"]) if d["share_qty"] is not None else None,
                   float(d["sell"]), float(d["defect"]), float(d["scrap"]),
                   float(d["sell_rate"]) if d["sell_rate"] is not None else None,
                   float(d["scrap_rate"]) if d["scrap_rate"] is not None else None,
                   float(d["goods"]), float(d["refund"]),
                   float(d["share_refund"]) if d["share_refund"] is not None else None])
        for j in range(1, len(head) + 1):
            ws.cell(i, j).border = box
        for j in (3, 4, 6, 7, 8, 11, 12):
            ws.cell(i, j).number_format = "#,##0.00"
        for j in (5, 9, 10, 13):
            ws.cell(i, j).number_format = "0.00%"
        if d["scrap_rate"] is not None and d["scrap_rate"] >= Decimal("0.3"):
            for j in range(1, len(head) + 1):
                ws.cell(i, j).fill = red
    t = res["total"]
    last = 3 + len(res["by_reason"])
    ws.cell(last, 1, "合计").font = Font(bold=True)
    ws.cell(last, 2, t["orders"]).font = Font(bold=True)
    for col, key in ((3, "qty"), (4, "recv"), (6, "sell"), (7, "defect"), (8, "scrap"),
                     (11, "goods"), (12, "refund")):
        c = ws.cell(last, col, float(t[key]))
        c.number_format = "#,##0.00"
    for col, key in ((9, "sell_rate"), (10, "scrap_rate")):
        if t[key] is not None:
            c = ws.cell(last, col, float(t[key]))
            c.number_format = "0.00%"
    for j in range(1, len(head) + 1):
        ws.cell(last, j).font = Font(bold=True)
        ws.cell(last, j).fill = green
        ws.cell(last, j).border = box
    for j, w in enumerate([18, 9, 9, 9, 9, 10, 8, 8, 9, 9, 12, 12, 9], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "B3"

    ws2 = wb.create_sheet("按商品")
    head2 = ["商品编码", "商品名", "退货单数", "退货数量", "到货数量", "可二次销售", "残次", "报废",
             "未质检", "可售率", "残次率", "报废率", "货值", "退款金额", "退款÷货值"]
    ws2.append(head2)
    _style(ws2, 1, len(head2), head_fill, center, box)
    for i, d in enumerate(res["by_sku"], 2):
        ws2.append([d["sku"], d["pname"], d["orders"], float(d["qty"]), float(d["recv"]),
                    float(d["sell"]), float(d["defect"]), float(d["scrap"]), float(d["unchecked"]),
                    float(d["sell_rate"]) if d["sell_rate"] is not None else None,
                    float(d["defect_rate"]) if d["defect_rate"] is not None else None,
                    float(d["scrap_rate"]) if d["scrap_rate"] is not None else None,
                    float(d["goods"]), float(d["refund"]),
                    float(d["refund_rate"]) if d["refund_rate"] is not None else None])
        for j in range(1, len(head2) + 1):
            ws2.cell(i, j).border = box
        for j in (4, 5, 6, 7, 8, 9, 13, 14):
            ws2.cell(i, j).number_format = "#,##0.00"
        for j in (10, 11, 12, 15):
            ws2.cell(i, j).number_format = "0.00%"
        if d["scrap_rate"] is not None and d["scrap_rate"] >= Decimal("0.3"):
            for j in range(1, len(head2) + 1):
                ws2.cell(i, j).fill = red
    for j, w in enumerate([11, 20, 9, 9, 9, 10, 8, 8, 8, 9, 9, 9, 12, 12, 10], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    ws2.freeze_panes = "C2"

    ws3 = wb.create_sheet("商品×质检结果")
    head3 = ["商品编码", "商品名", "可二次销售", "残次", "报废", "未质检", "到货合计", "可售率"]
    ws3.append(head3)
    _style(ws3, 1, len(head3), head_fill, center, box)
    for i, d in enumerate(res["by_sku"], 2):
        ws3.append([d["sku"], d["pname"], float(d["sell"]), float(d["defect"]),
                    float(d["scrap"]), float(d["unchecked"]), float(d["recv"]),
                    float(d["sell_rate"]) if d["sell_rate"] is not None else None])
        for j in range(1, len(head3) + 1):
            ws3.cell(i, j).border = box
        for j in (3, 4, 5, 6, 7):
            ws3.cell(i, j).number_format = "#,##0.00"
        ws3.cell(i, 8).number_format = "0.00%"
    t = res["total"]
    last = 2 + len(res["by_sku"])
    ws3.cell(last, 1, "合计").font = Font(bold=True)
    for col, key in ((3, "sell"), (4, "defect"), (5, "scrap"), (6, "unchecked"), (7, "recv")):
        c = ws3.cell(last, col, float(t[key]))
        c.number_format = "#,##0.00"
    if t["sell_rate"] is not None:
        c = ws3.cell(last, 8, float(t["sell_rate"]))
        c.number_format = "0.00%"
    for j in range(1, len(head3) + 1):
        ws3.cell(last, j).font = Font(bold=True)
        ws3.cell(last, j).fill = green
        ws3.cell(last, j).border = box
    for j, w in enumerate([11, 20, 11, 8, 8, 8, 10, 9], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))


def build_problems_xlsx(out, res, meta):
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
    ws.title = "异常清单"
    ws.append(["异常清单（✘ 必须改、⚠ 留意、· 看一眼）"])
    ws["A1"].font = Font(bold=True, size=13)
    n_bad = sum(1 for p in res["problems"] if p["lv"] == "✘")
    n_warn = sum(1 for p in res["problems"] if p["lv"] == "⚠")
    n_info = sum(1 for p in res["problems"] if p["lv"] == "·")
    ws.append([f"共 {len(res['problems'])} 条：✘ {n_bad} 条，⚠ {n_warn} 条，· {n_info} 条。"
               f"有 ✘ 的行不计入合计，数量金额里没有它。"])
    head = ["级别", "行号", "退货单号", "问题", "怎么改"]
    ws.append(head)
    _style(ws, 3, len(head), head_fill, center, box)
    for i, p in enumerate(res["problems"], 4):
        ws.append([p["lv"], p["row"] or "", p["who"], p["what"], p["fix"]])
        fill = red if p["lv"] == "✘" else (yellow if p["lv"] == "⚠" else None)
        for j in range(1, len(head) + 1):
            ws.cell(i, j).border = box
            ws.cell(i, j).alignment = Alignment(vertical="top", wrap_text=True)
            if fill:
                ws.cell(i, j).fill = fill
    for j, w in enumerate([6, 7, 18, 56, 62], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    if not res["problems"]:
        ws.cell(4, 1, "没有发现问题。")
    wb.save(str(out))


def _style(ws, row, n, fill, center, box):
    from openpyxl.styles import Font
    for j in range(1, n + 1):
        c = ws.cell(row, j)
        c.font = Font(bold=True)
        c.fill = fill
        c.alignment = center
        c.border = box


# ---------- 文字汇总 ----------

def build_text(res, meta):
    t = res["total"]
    print(f"退货 {len(res['rows'])} 单，计入 {t['orders']} 单"
          f"（有 ✘ 的 {len(res['rows']) - t['orders']} 单不计）")
    print("\n一、总览")
    print(f"  退货数量 {money(t['qty'])}　到货 {money(t['recv'])}　货值 {money(t['goods'])}"
          f"　退款 {money(t['refund'])}　退款÷货值 {pct(t['refund_rate'])}")
    print(f"  可售率 {pct(t['sell_rate'])}（{money(t['sell'])} 件）"
          f"　残次率 {pct(t['defect_rate'])}（{money(t['defect'])} 件）"
          f"　报废率 {pct(t['scrap_rate'])}（{money(t['scrap'])} 件）")
    print(f"  未质检 {t['pending']} 单（{money(t['unchecked'])} 件，占 {pct(t['unchecked_rate'])}）"
          f"　超时未质检 {t['overdue']} 单　平均质检 "
          + (f"{t['qc_avg']:.1f} 天" if t["qc_avg"] is not None else "—"))

    print("\n二、按原因")
    rows = []
    for d in res["by_reason"][:10]:
        rows.append([d["reason"][:12], str(d["orders"]), money(d["recv"]),
                     pct(d["share_qty"]), pct(d["sell_rate"]), pct(d["scrap_rate"]),
                     money(d["refund"]), pct(d["share_refund"])])
    print_table(["退货原因", "单数", "到货", "数量占比", "可售率", "报废率", "退款", "退款占比"], rows)
    if len(res["by_reason"]) > 10:
        print(f"  （还有 {len(res['by_reason']) - 10} 类原因，见「按原因」）")

    print("\n三、按商品")
    rows = []
    for d in res["by_sku"][:8]:
        rows.append([d["sku"][:10], d["pname"][:14], str(d["orders"]), money(d["recv"]),
                     pct(d["sell_rate"]), pct(d["scrap_rate"]), money(d["refund"])])
    print_table(["商品编码", "商品名", "单数", "到货", "可售率", "报废率", "退款"], rows)
    if len(res["by_sku"]) > 8:
        print(f"  （还有 {len(res['by_sku']) - 8} 个商品，见「按商品」）")

    print("\n四、按客户")
    rows = []
    for d in res["by_cust"][:8]:
        rows.append([d["cust"][:14], str(d["orders"]), str(d["orig_orders"]), money(d["recv"]),
                     pct(d["sell_rate"]), money(d["refund"]), pct(d["share"])])
    print_table(["客户", "单数", "原订单", "到货", "可售率", "退款", "退款占比"], rows)
    if len(res["by_cust"]) > 8:
        print(f"  （还有 {len(res['by_cust']) - 8} 个客户，见「按客户」）")

    bad = [p for p in res["problems"] if p["lv"] == "✘"]
    warn = [p for p in res["problems"] if p["lv"] == "⚠"]
    info = [p for p in res["problems"] if p["lv"] == "·"]
    print(f"\n五、数据检查：✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
    for p in res["problems"][:8]:
        where = f"第 {p['row']} 行" if p["row"] else "汇总"
        print(f"  {p['lv']} {where}　{p['who']}　{p['what']}")
    if len(res["problems"]) > 8:
        print(f"  （还有 {len(res['problems']) - 8} 条，见「异常清单」）")
    if not res["problems"]:
        print("  没发现问题。")


# ---------- 命令 ----------

def load_input(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    sheets = open_book(f, a.sheet)
    if a.sheet:
        name, rows = sheets[0]
        hrow, cols, sc = find_header(rows, RET_ALIASES, RET_ORDER, score_table)
        if hrow is None or sc < 0:
            raise hk.UserError(f"「{name}」不像退货记录：表头里要有「退货单号」和「退货数量」或「到货数量」")
        return f, name, rows, hrow, cols
    best = (-1, None)
    for name, rows in sheets:
        hrow, cols, sc = find_header(rows, RET_ALIASES, RET_ORDER, score_table)
        if sc > best[0]:
            best = (sc, (name, rows, hrow, cols))
    if best[0] < 0:
        raise hk.UserError("没找到退货记录表：表头里要有「退货单号」和「退货数量」（或到货数量）；"
                           "一张 Excel 有多张表时用 --sheet 指定")
    name, rows, hrow, cols = best[1]
    return f, name, rows, hrow, cols


def cmd_report(a):
    f, sname, rows, hrow, cols = load_input(a)
    recs = parse_rows(rows, hrow, cols)
    if not recs:
        raise hk.UserError(f"「{sname}」里只有表头，没有退货记录；先跑 sample 看看表该怎么填")
    no_recv = "recv" not in cols
    if no_recv:  # 没有到货数量列时，按退货数量当到货数量（货全到了）
        for r in recs:
            r["recv"] = r["qty"]
    today = parse_date(a.today) or date.today()
    try:
        sla = int(a.sla_days)
    except (TypeError, ValueError):
        raise hk.UserError("--sla-days 要写整数，比如 3")
    if sla < 0:
        raise hk.UserError("--sla-days 不能是负数")
    res = analyze(recs, today, sla)

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    x1 = hk.new_path(out_dir / "退货质检台账.xlsx")
    x2 = hk.new_path(out_dir / "原因与商品分析.xlsx")
    x3 = hk.new_path(out_dir / "异常清单.xlsx")
    meta = {
        "today": today.isoformat(),
        "note": (f"数据来源：「{f.name}（工作表「{sname}」）」；基准日 {today.isoformat()}，"
                 f"质检时限 {sla} 天；有 ✘ 的行标红、不计入合计。"),
    }
    build_ledger_xlsx(x1, res, meta)
    build_analysis_xlsx(x2, res, meta)
    build_problems_xlsx(x3, res, meta)

    print(f"读表：{f.name}　工作表「{sname}」")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(RET_NAME[r] for r in RET_ORDER if r in cols))
    if no_recv:
        print("  ⚠ 没找到「到货数量」列，按退货数量当到货数量算；有少到货的会看不出来")
    build_text(res, meta)
    print("\n已生成：")
    print(f"  {x1}")
    print("    5 张表：质检明细（逐单货值、退款、质检结果、质检天数）、总览（各项指标带算式）、"
          "按客户、按处理方式、口径说明")
    print(f"  {x2}")
    print("    3 张表：按原因（含数量占比、报废率）、按商品（含三个率、退款÷货值）、商品×质检结果")
    print(f"  {x3}")
    print("    1 张表：异常清单（级别、行号、问题、怎么改）")
    print("\n改完数据重跑一次即可；同名文件不覆盖，会自动加 _2。")
    return 0


def cmd_check(a):
    """内置小例子自检：算得对不对，不依赖任何文件"""
    print("内置例子自检（退货入库质检）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    today = date(2026, 12, 7)

    def R(rno, qty, recv, price, result="", handle="", arrive=None, check=None,
          refund=0, cust="客户甲", sku="SKU1", pname="商品一", reason="质量问题", row=0):
        r = {"rno": rno, "order": "PO" + rno, "cust": cust, "sku": sku, "pname": pname,
             "qty": to_dec(qty), "qty_raw": qty, "recv": to_dec(recv), "recv_raw": recv,
             "price": to_dec(price), "price_raw": price, "reason": reason,
             "arrive": arrive, "arrive_raw": arrive, "check": check, "check_raw": check,
             "result_raw": result, "result_kind": result_kind(result),
             "handle_raw": handle, "handle_kind": handle_kind(handle),
             "refund": to_dec(refund), "refund_raw": refund, "row": row}
        return r

    base = [
        R("TH01", 10, 10, 100, "可二次销售", "退款", today - timedelta(days=10),
          today - timedelta(days=9), 900, row=2),
        R("TH02", 6, 6, 100, "残次", "换货", today - timedelta(days=10),
          today - timedelta(days=9), 0, row=3),
        R("TH03", 4, 4, 100, "报废", "退款", today - timedelta(days=10),
          today - timedelta(days=9), 400, row=4),
    ]

    print("\n例子 1：可售率、残次率、报废率")
    r = analyze(base, today)
    t = r["total"]
    ok(t["recv"] == Decimal("20.00"), f"到货合计 = 10 + 6 + 4 = {money(t['recv'])} 件")
    ok(t["sell"] == Decimal("10.00") and t["sell_rate"] == Decimal("0.5"),
       f"可售率 = 10 ÷ 20 = {pct(t['sell_rate'])}")
    ok(t["defect"] == Decimal("6.00") and t["defect_rate"] == Decimal("0.3"),
       f"残次率 = 6 ÷ 20 = {pct(t['defect_rate'])}")
    ok(t["scrap"] == Decimal("4.00") and t["scrap_rate"] == Decimal("0.2"),
       f"报废率 = 4 ÷ 20 = {pct(t['scrap_rate'])}")
    ok(t["sell_rate"] + t["defect_rate"] + t["scrap_rate"] + t["unchecked_rate"] == 1,
       "四个率加起来 = 100%")

    print("\n例子 2：货值、退款、退款÷货值")
    ok(t["goods"] == Decimal("2000.00"), f"货值 = 10×100 + 6×100 + 4×100 = {money(t['goods'])}")
    ok(t["refund"] == Decimal("1300.00"), f"退款 = 900 + 0 + 400 = {money(t['refund'])}")
    ok(t["diff"] == Decimal("700.00"), f"货值 − 退款 = {money(t['diff'])}（换货那单没退钱）")
    ok(t["refund_rate"] == Decimal("0.65"), f"退款 ÷ 货值 = 1300 ÷ 2000 = {pct(t['refund_rate'])}")

    print("\n例子 3：未质检也算进分母")
    r2 = analyze(base + [R("TH04", 5, 5, 100, "", "", today - timedelta(days=1), None, 0, row=5)], today)
    t2 = r2["total"]
    ok(t2["recv"] == Decimal("25.00"), f"到货 = 20 + 5 = {money(t2['recv'])} 件")
    ok(t2["sell_rate"] == Decimal("0.4"), f"可售率 = 10 ÷ 25 = {pct(t2['sell_rate'])}")
    ok(t2["unchecked"] == Decimal("5.00") and t2["unchecked_rate"] == Decimal("0.2"),
       f"未质检占比 = 5 ÷ 25 = {pct(t2['unchecked_rate'])}")
    ok(not any(p["lv"] == "⚠" and "没质检" in p["what"] for p in r2["problems"]),
       "到货才 1 天，不报超时")

    print("\n例子 4：到货超过 3 天没质检")
    r3 = analyze([R("TH05", 3, 3, 50, "", "", today - timedelta(days=5), None, 0, row=2)], today)
    ok(any(p["lv"] == "⚠" and "5 天还没质检" in p["what"] for p in r3["problems"]),
       "到货 5 天、没质检 → 报超时")
    r4 = analyze([R("TH06", 3, 3, 50, "可二次销售", "退款",
                    today - timedelta(days=10), today - timedelta(days=4), 150, row=2)], today)
    ok(any("质检用了 6 天" in p["what"] for p in r4["problems"]), "质检用了 6 天 → 报超时")
    r5 = analyze([R("TH07", 3, 3, 50, "", "", today - timedelta(days=5), None, 0, row=2)], today, sla=7)
    ok(not any("没质检" in p["what"] for p in r5["problems"]), "--sla-days 7 时 5 天不报")

    print("\n例子 5：到货数量和退货数量不符")
    r6 = analyze([R("TH08", 10, 7, 10, "可二次销售", "退款", today - timedelta(days=2),
                    today - timedelta(days=1), 100, row=2)], today)
    ok(any("比退货数量 10 少 3 件" in p["what"] for p in r6["problems"]), "到货 7 < 退货 10 → 报少到货")
    ok(r6["total"]["recv"] == Decimal("7.00") and r6["total"]["qty"] == Decimal("10.00"),
       f"分母用到货 7 件，不是退货 10 件（货值按 10 件算 {money(r6['total']['goods'])}）")

    print("\n例子 6：退款超过退货数量 × 单价")
    r7 = analyze([R("TH09", 2, 2, 50, "残次", "退款", today - timedelta(days=2),
                    today - timedelta(days=1), 150, row=2)], today)
    ok(any("超过按退货数量 × 单价算的货值" in p["what"] for p in r7["problems"]),
       "退 150 > 2×50=100 → 报 ⚠")
    ok(r7["total"]["refund"] == Decimal("150.00"), "只提醒，退款金额照常计入（不改用户的数）")

    print("\n例子 7：同一订单多次退货")
    a1 = R("TH10", 2, 2, 100, "可二次销售", "退款", today - timedelta(days=6),
           today - timedelta(days=5), 200, row=2)
    a2 = R("TH11", 1, 1, 100, "报废", "退款", today - timedelta(days=4),
           today - timedelta(days=3), 100, row=3)
    a2["order"] = a1["order"]
    r8 = analyze([a1, a2], today)
    ok(sum(1 for p in r8["problems"] if "退了 2 次" in p["what"]) == 2, "两张单同一个原订单号 → 两行都报")

    print("\n例子 8：各种数据错误")
    bad = [
        R("TH20", 2, 2, 100, "可二次销售", "退款", today - timedelta(days=2),
          today - timedelta(days=1), 200, row=2),
        R("TH20", 2, 2, 100, "可二次销售", "退款", today - timedelta(days=2),
          today - timedelta(days=1), 200, row=3),
        R("TH21", 2, 2, 0, "可二次销售", "退款", today - timedelta(days=2),
          today - timedelta(days=1), 200, row=4),
        R("TH22", -1, -1, 100, "可二次销售", "退款", today - timedelta(days=2),
          today - timedelta(days=1), 0, row=5),
        R("TH23", 2, 2, 100, "待定", "退款", today - timedelta(days=2),
          today - timedelta(days=1), 200, row=6),
        R("TH24", 2, 2, 100, "可二次销售", "退款", today - timedelta(days=2),
          today - timedelta(days=5), 200, row=7),
    ]
    r9 = analyze(bad, today)
    what = [p["what"] for p in r9["problems"]]
    ok(any("重复" in w for w in what), "退货单号重复 → 报 ✘")
    ok(any("单价 0" in w for w in what), "单价 0 → 报 ✘")
    ok(any("不是正数" in w for w in what), "退货数量 −1 → 报 ✘")
    ok(any("「待定」认不出" in w for w in what), "质检结果「待定」→ 报 ✘")
    ok(any("日期倒挂" in w for w in what), "质检日早于到货日 → 报 ⚠")
    ok(r9["total"]["orders"] == 2,
       f"4 行有 ✘ 不计入，剩下第 1 行和日期倒挂那行计入（计入 {r9['total']['orders']} 单）")

    print("\n例子 9：金额精度")
    r10 = analyze([R("TH30", 3, 3, "19.9", "可二次销售", "退款", today - timedelta(days=2),
                     today - timedelta(days=1), "59.7", row=2)], today)
    ok(r10["total"]["goods"] == Decimal("59.70"), f"3 × 19.9 = {money(r10['total']['goods'])}")
    ok(r10["total"]["diff"] == Decimal("0.00"), "货值 − 退款 = 0，没有浮点尾巴")

    print("\n例子 10：按原因、按处理方式、按商品、按客户")
    ok([d["reason"] for d in r["by_reason"]] == ["质量问题"], "按原因分组")
    ok(sorted(d["handle"] for d in r["by_handle"]) == ["换货", "退款"], "按处理方式分组")
    ok(len(r["by_sku"]) == 1 and r["by_sku"][0]["recv"] == Decimal("20.00"), "按商品分组")
    ok(len(r["by_cust"]) == 1 and r["by_cust"][0]["share"] == Decimal("1"), "按客户分组，退款占比 100%")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：可售率、残次率、报废率、未质检占比、货值、退款、退款÷货值、"
          "超时未质检、质检超时、数量不符、退款超货值、同单多次退货、单号重复、日期倒挂、金额精度都对。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    today = parse_date(a.today) or date.today()
    out = Path(a.out).expanduser() if a.out else Path.cwd() / "退货入库记录.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "退货入库记录.xlsx"
    out = hk.new_path(out)

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    center = Alignment(horizontal="center")
    wb = Workbook()

    goods = [
        ("SKU001", "304 保温杯 500ml", 49),
        ("SKU002", "蓝牙耳机 T5", 129),
        ("SKU003", "纯棉四件套 1.8m", 199),
        ("SKU004", "儿童书包 太空款", 89),
        ("SKU005", "声波电动牙刷", 159),
        ("SKU006", "空气炸锅 4L", 299),
        ("SKU007", "加湿器 3L", 119),
        ("SKU008", "运动鞋 42 码", 259),
        ("SKU009", "洗发水 750ml", 59),
        ("SKU010", "手机支架 磁吸", "19.9"),
    ]
    custs = ["杭州云集贸易", "上海简购电商", "成都坐标商贸", "广州汇通数码",
             "北京星野文化", "深圳优品汇", "武汉起点生活", "西安人和百货"]
    reasons = ["质量问题", "尺寸不符", "包装破损", "发错货", "七天无理由",
               "功能故障", "少件漏发", "颜色差异"]
    # 每种质检结果的（重量、处理方式、是否退款）
    mix = [("可二次销售", "退款", True)] * 22 + [("残次", "换货", False)] * 6 + \
          [("残次", "维修", False)] * 4 + [("报废", "退款", True)] * 5 + \
          [("可二次销售", "换货", False)] * 3

    head = ["退货单号", "原订单号", "客户", "商品编码", "商品名", "退货数量", "到货数量",
            "单价", "退货原因", "到货日", "质检日", "质检结果", "处理方式", "退款金额"]

    def write_sheet(ws, title, rows, note=None):
        ws.append([title])
        ws["A1"].font = Font(bold=True, size=12)
        if note:
            ws.append([note])
        ws.append(head)
        for j, h in enumerate(head, 1):
            c = ws.cell(ws.max_row, j)
            c.font = Font(bold=True)
            c.fill = head_fill
            c.alignment = center
        for row in rows:
            ws.append(list(row))
            i = ws.max_row
            ws.cell(i, 10).number_format = "yyyy-mm-dd"
            ws.cell(i, 11).number_format = "yyyy-mm-dd"
            for j in (8, 14):
                ws.cell(i, j).number_format = "#,##0.00"
        for j, w in enumerate([15, 15, 17, 11, 20, 9, 9, 9, 13, 11, 11, 12, 10, 11], 1):
            ws.column_dimensions[get_column_letter(j)].width = w

    ws = wb.active
    ws.title = "退货记录"
    rows = []
    # 40 条：干净数据，只有两单拆成两次退（同一订单多次退货，⚠ 级别）
    for n in range(40):
        sku, pname, price = goods[n % 10]
        cust = custs[(n * 3) % 8]
        reason = reasons[(n * 5) % 8]
        result, handle, do_refund = mix[n % len(mix)]
        qty = 1 + (n % 3)
        recv = qty
        arrive = today - timedelta(days=2 + (n * 33) // 39)
        check = arrive + timedelta(days=1 + (n % 3))
        if check > today:
            check = today
        if do_refund:
            refund = qty * float(price)
        else:
            refund = 0
        if result == "残次" and handle == "维修":
            refund = 0
        if n in (14, 15, 26, 27):  # 两单各退两次
            order = f"PO{20261200 + (n // 2) * 7:06d}"
            arrive = today - timedelta(days=3 + n % 4)
            check = arrive + timedelta(days=1)
        else:
            order = f"PO{20261200 + n:06d}"
        if n in (5, 21):  # 还在等质检
            result, handle, check, refund = "", "", None, 0
            arrive = today - timedelta(days=1 + n % 2)
        rows.append((f"TH{202612000 + n}", order, cust, sku, pname, qty, recv, price,
                     reason, arrive, check, result, handle, refund))
    write_sheet(ws, "退货记录（示例，40 条；数字是编的）", rows,
                "质检结果三选一：可二次销售 / 残次 / 报废；处理方式三选一：退款 / 换货 / 维修。"
                "还没质检的，质检日、质检结果、处理方式整格留空。")

    ws2 = wb.create_sheet("问题示例")
    bad = [
        ("THP001", "PO900001", "杭州云集贸易", "SKU001", "304 保温杯 500ml", 2, 2, 49,
         "质量问题", today - timedelta(days=4), today - timedelta(days=3), "可二次销售", "退款", 150),
        ("THP001", "PO900002", "上海简购电商", "SKU002", "蓝牙耳机 T5", 1, 1, 129,
         "功能故障", today - timedelta(days=4), today - timedelta(days=3), "报废", "退款", 129),
        ("THP003", "PO900003", "成都坐标商贸", "SKU003", "纯棉四件套 1.8m", 5, 3, 199,
         "尺寸不符", today - timedelta(days=3), today - timedelta(days=2), "可二次销售", "退款", 995),
        ("THP004", "PO900004", "广州汇通数码", "SKU004", "儿童书包 太空款", 2, 2, 89,
         "包装破损", today - timedelta(days=6), None, "", "", 0),
        ("THP005", "PO900005", "北京星野文化", "SKU005", "声波电动牙刷", 1, 1, 159,
         "质量问题", today - timedelta(days=2), today - timedelta(days=3), "残次", "维修", 0),
        ("THP006", "PO900006", "深圳优品汇", "SKU006", "空气炸锅 4L", 1, 1, 299,
         "功能故障", today - timedelta(days=2), today - timedelta(days=1), "待定", "退款", 299),
        ("THP007", "PO900007", "武汉起点生活", "SKU007", "加湿器 3L", 2, 2, 0,
         "少件漏发", today - timedelta(days=2), today - timedelta(days=1), "可二次销售", "退款", 238),
        ("THP008", "PO900008", "西安人和百货", "SKU008", "运动鞋 42 码", 1, 1, 259,
         "尺寸不符", today - timedelta(days=2), today - timedelta(days=1), "可二次销售", "退款", 259),
        ("THP009", "PO900008", "西安人和百货", "SKU008", "运动鞋 42 码", 1, 1, 259,
         "质量问题", today - timedelta(days=1), today, "报废", "退款", 259),
    ]
    write_sheet(ws2, "问题示例表：故意留了 8 处问题，跑 report 退货入库记录.xlsx --sheet 问题示例 看抓不抓得住",
                bad)
    labels = [
        "1. 退款 150 超过 2 × 49 = 98 的货值（⚠，可能含运费或补偿）",
        "2. 第 2 行退货单号 THP001 和第 1 行重复（✘，只计第一次）",
        "3. 到货 3 件比退货 5 件少 2 件（⚠，分母用到货数量）",
        "4. 第 4 行到货 6 天还没质检（⚠，超过 3 天）",
        "5. 第 5 行质检日早于到货日，日期倒挂（⚠）",
        "6. 第 6 行质检结果「待定」认不出（✘，三档只能写 可二次销售 / 残次 / 报废）",
        "7. 第 7 行单价写 0（✘，算不出货值）",
        "8. 最后两行原订单号相同，同一订单多次退货（⚠）",
    ]
    for i, t_ in enumerate(labels, ws2.max_row + 1):
        ws2.cell(i, 1, t_)
        ws2.merge_cells(start_row=i, start_column=1, end_row=i, end_column=14)

    wb.save(str(out))
    print(f"已存：{out}（两张表：退货记录 40 条、问题示例 8 条）")
    print("退货记录：10 个商品、8 个客户、8 类退货原因、时间排在过去 45 天；"
          "可二次销售 25 条、残次 10 条、报废 5 条，2 条还在等质检。")
    print("\n接着跑：report 退货入库记录.xlsx")
    print("　　　　report 退货入库记录.xlsx --sheet 问题示例（看检查抓不抓得住）")
    print("　　　　report 退货入库记录.xlsx --sla-days 5（质检时限放宽到 5 天）")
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
    print("只用 openpyxl 和标准库（decimal 做金额），不需要 pandas、numpy。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="ri.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("report", help="出退货质检台账、原因与商品分析、异常清单三个 Excel")
    c.add_argument("file", help="退货记录文件（xlsx/csv）")
    c.add_argument("--sheet", help="记录在第几张表（文件里有多张表时用）")
    c.add_argument("--sla-days", default=str(SLA_DAYS),
                   help="到货后多少天内要质检完，超过算超时（默认 3 天）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c.add_argument("--today", help="基准日（默认今天）；算超时天数用")

    c = s.add_parser("check", help="内置小例子自检：可售率、超时、数量不符、退款超货值算得对不对")
    c.add_argument("--today", help="自检用的基准日（默认 2026-12-07，固定值方便核对）")

    c = s.add_parser("sample", help="造示例：退货记录 40 条 + 问题示例 8 条")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    c.add_argument("--today", help="示例日期按哪天往前排（默认今天）")
    return hk.run(p, {"report": cmd_report, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
