"""电商对账·平台结算核对：读订单表和结算单，按订单号匹配，找出少结（订单有、结算没有）、
对不上（结算有、订单没有）、金额差超过 0.01、佣金/服务费按费率算不对、退款没冲减、运费险差异，
出《对账差异表.xlsx》和《对账说明.docx》。全部在本机算，不联网、不调模型、只读指定的文件。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
import unicodedata
from pathlib import Path

import hk_route as hk

# 开发时 hk_route 从 _common 导入，ROOT 会指到上一级；routes.json 在本技能目录里，纠正一下
if not (hk.ROOT / "references" / "routes.json").exists():
    hk.ROOT = Path(__file__).resolve().parent.parent

DISCLAIM = ("差异是按两份表的数比对出来的：账期、活动费率、优惠券分摊、跨月退款这些表里没有的信息，"
            "可能造成误判，确认后再找平台。金额以财务账和平台后台为准。")

TOL = 0.01          # 金额差阈值（元）；小于等于这个数不算差异
DEFAULT_RATE = 0.05
MAX_ROWS = 50000    # 单表最多读 5 万行，超过会截断并提示按月拆

MONEY = ("amount", "refund", "commission", "freight", "settle")
ROLE_NAME = {"id": "订单号", "amount": "金额", "refund": "退款", "commission": "佣金/服务费",
             "freight": "运费险", "settle": "结算金额", "status": "状态"}

# 表头别名：先精确匹配，再按最长别名匹配
ALIASES = {
    "id": ["子订单号", "子订单编号", "平台订单号", "订单编号", "订单号", "交易单号", "交易号",
           "订单id", "子单号", "orderno", "orderid", "order_id", "order no"],
    "settle": ["实际结算金额", "结算金额", "应结金额", "实际到账", "到账金额", "实收金额", "打款金额",
               "结算款", "应结", "settlement", "settle"],
    "refund": ["退货退款金额", "退款金额", "退款总额", "退款", "退货金额", "refund"],
    "commission": ["平台服务费", "技术服务费", "平台佣金", "佣金金额", "平台扣费", "服务费", "佣金",
                   "扣费", "commission", "fee"],
    "freight": ["退货运费险", "运费险金额", "运费险扣费", "运费险", "insurance"],
    "amount": ["实付金额", "买家实付", "支付金额", "成交金额", "订单金额", "商品金额", "应付金额",
               "金额", "amount", "paid"],
    "status": ["订单状态", "结算状态", "状态", "status"],
}
ROLE_ORDER = ["id", "settle", "refund", "commission", "freight", "amount", "status"]
EXCLUDE = ("率", "占比", "比重", "笔数", "单量", "数量", "合计")

TYPES = {
    "short": ("少结（订单有、结算没有）", "✘", "先查结算单是不是账期没到；过了账期就开工单要补。"),
    "nosettle": ("不结算（已关闭/全额退款）", "·", "确认订单状态是对的，不用追。"),
    "orphan": ("对不上（结算有、订单没有）", "✘", "先查是不是别的店铺、预售尾款、补差价单；不是自己的单找平台撤掉。"),
    "refund": ("退款没冲减", "✘", "要平台提供退款明细和冲减时点；跨月退款常在下期结算冲回，先看下期。"),
    "comm_up": ("佣金/服务费多扣", "✘", "拿合同费率和活动费率核对；费率不同先调口径，不是每笔都要钱。"),
    "comm_down": ("佣金/服务费少扣", "⚠", "按合同该扣没扣，先确认是不是活动减免，别直接当收入。"),
    "comm_note": ("佣金记录与到账不一致", "⚠", "佣金列和费率对不上，但到账金额是按正确佣金算的，核对账单即可。"),
    "freight": ("运费险差异", "⚠", "对保单号和承保笔数；退货运费险有的平台会退保费。"),
    "freight_note": ("运费险记录与到账不一致", "⚠", "记录和到账对不上，先确认是不是按订单笔数扣的。"),
    "amt_short": ("结算金额少了", "✘", "先排除优惠券分摊、平台补贴、积分抵扣，再开工单。"),
    "amt_over": ("结算金额多了", "⚠", "多结的先挂账，确认后在下期冲抵，别直接当收入。"),
    "no_settle_amt": ("结算金额空", "⚠", "结算单这一笔没有金额，先补数再对。"),
    "no_amount": ("订单金额空", "⚠", "订单表这一笔没有金额，算不出应结。"),
}
TYPE_ORDER = {"short": 0, "orphan": 1, "no_settle_amt": 2, "no_amount": 2, "refund": 3,
              "comm_up": 4, "comm_down": 5, "comm_note": 6, "freight": 7, "freight_note": 8,
              "amt_short": 9, "amt_over": 10, "nosettle": 11}


# ---------- 通用小工具 ----------

def dw(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n, right=False):
    s = "" if s is None else str(s)
    k = max(n - dw(s), 0)
    return " " * k + s if right else s + " " * k


def print_table(head, rows):
    widths = [max(dw(h), *(dw(r[i]) for r in rows)) if rows else dw(h) for i, h in enumerate(head)]
    print("  ".join(pad(h, widths[i]) for i, h in enumerate(head)))
    print("  ".join("-" * w for w in widths))
    for r in rows:
        print("  ".join(pad(v, widths[i], right=(i > 0)) for i, v in enumerate(r)))


def money(x):
    return "—" if x is None else f"{x:,.2f}"


def fmt_rate(r):
    return "—" if r is None else f"{r * 100:.2f}%".replace(".00%", "%")


# ---------- 读表 ----------

def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def unit_of(h):
    s = str(h or "")
    if "亿元" in s:
        return 1e8
    if "千元" in s:
        return 1e3
    if "万元" in s or "万" in s:
        return 1e4
    return 1


def detect_columns(headers):
    hs = [norm(h) for h in headers]
    found, used = {}, set()
    for role in ROLE_ORDER:
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            if h in ALIASES[role]:
                found[role] = i
                used.add(i)
                break
    cand = []
    for ri, role in enumerate(ROLE_ORDER):
        if role in found:
            continue
        for i, h in enumerate(hs):
            if i in used or not h or any(t in h for t in EXCLUDE):
                continue
            hit = [a for a in ALIASES[role] if a in h]
            if hit:
                cand.append((-max(len(a) for a in hit), ri, i, role))
    for _, _, i, role in sorted(cand):
        if role in found or i in used:
            continue
        found[role] = i
        used.add(i)
    return found


def find_header(rows):
    best = (0, None, {})
    for i, r in enumerate(rows[:12]):
        cols = detect_columns(r)
        score = len(cols) + (4 if "id" in cols else 0) + (2 if ("amount" in cols or "settle" in cols) else 0)
        if score > best[0]:
            best = (score, i, cols)
    return best[1], best[2]


def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "").replace("￥", "").replace("¥", "").replace("$", "")
    s = s.replace("（", "(").replace("）", ")")
    s = s.replace("元", "").replace(" ", "").replace("　", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--"):
        return None
    s = s.split("（")[0].split("(")[0]
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    neg = neg or s.startswith("负")
    s = s.lstrip("负")
    m = re.fullmatch(r"[+-]?\d+(?:\.\d+)?", s)
    if not m:
        return None
    x = float(s)
    return -x if neg else x


def clean_id(v):
    if v is None or isinstance(v, bool):
        return ""
    if isinstance(v, float):
        return str(int(v)) if v.is_integer() else str(v).strip()
    if isinstance(v, int):
        return str(v)
    return re.sub(r"\s+", "", str(v))


def read_rows(f, sheet=None):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet；Excel 才需要指定表名")
        text = hk.read_text(f)
        head = text[:4000]
        delim = "\t" if head.count("\t") > head.count(",") else ","
        rows = [list(r) for r in csv.reader(io.StringIO(text), delimiter=delim)]
        return rows[:MAX_ROWS], "CSV", len(rows) > MAX_ROWS
    try:
        from openpyxl import load_workbook
    except ImportError:
        raise hk.UserError("没装 openpyxl：运行 pip install -r requirements.txt")
    try:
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
        best = None
        for name in names:
            rows = [list(r) for r in wb[name].iter_rows(values_only=True)]
            trunc = len(rows) > MAX_ROWS
            if trunc:
                rows = rows[:MAX_ROWS]
            if not rows:
                continue
            hr, cols = find_header(rows)
            score = len(cols) + (4 if "id" in cols else 0) + (2 if "settle" in cols else 0)
            if best is None or score > best[0]:
                best = (score, name, rows, trunc)
        if best is None:
            raise hk.UserError("这个 Excel 是空的")
        return best[2], best[1], best[3]
    finally:
        wb.close()


def guess_kind(f, cols):
    n = f.stem.lower()
    if any(k in n for k in ("结算", "对账", "settle", "statement")):
        return "settle"
    if any(k in n for k in ("订单", "order")):
        return "order"
    if "settle" in cols and ("amount" not in cols or "refund" not in cols):
        return "settle"
    return "order"


def load_table(f, sheet=None, kind=None):
    rows, sheetname, truncated = read_rows(f, sheet)
    hrow, cols = find_header(rows)
    if hrow is None or not cols:
        raise hk.UserError("没找到表头：第一行写列名（订单号、金额、退款金额、佣金、结算金额），第二行开始写数")
    headers = rows[hrow]
    kind = kind or guess_kind(f, cols)
    units = {r: unit_of(headers[i]) for r, i in cols.items() if r in MONEY}
    recs, blank, nonnum, num_ids = [], [], {r: [] for r in MONEY}, 0
    for idx in range(hrow + 1, len(rows)):
        r = rows[idx] or []
        if not any(c is not None and str(c).strip() != "" for c in r):
            continue
        rn = idx + 1
        raw_id = r[cols["id"]] if ("id" in cols and cols["id"] < len(r)) else None
        sid = clean_id(raw_id)
        if isinstance(raw_id, (int, float)) and not isinstance(raw_id, bool):
            num_ids += 1
        if not sid:
            blank.append(rn)
            continue
        if re.match(r"^(合\s*计|总\s*计|小\s*计)", sid):
            continue
        rec = {"row": rn, "id": sid, "key": sid.lower()}
        for role in MONEY:
            if role in cols and cols[role] < len(r):
                cell = r[cols[role]]
                v = to_num(cell)
                rec[role] = None if v is None else round(v * units.get(role, 1), 2)
                if v is None and cell is not None and str(cell).strip() != "":
                    nonnum[role].append((rn, str(cell)[:12]))
        sv = r[cols["status"]] if ("status" in cols and cols["status"] < len(r)) else None
        rec["status"] = "" if sv is None else str(sv).strip()
        recs.append(rec)
    return {"path": f, "name": f.name, "sheet": sheetname, "hrow": hrow, "headers": headers,
            "cols": cols, "kind": kind, "units": units, "recs": recs, "blank": blank,
            "nonnum": nonnum, "num_ids": num_ids, "truncated": truncated}


def group(recs):
    out, order = {}, []
    for rec in recs:
        g = out.get(rec["key"])
        if g is None:
            g = {"key": rec["key"], "id": rec["id"], "n": 0, "status": "", "first": rec}
            for m in MONEY:
                g[m] = None
            out[rec["key"]] = g
            order.append(rec["key"])
        g["n"] += 1
        for m in MONEY:
            if rec.get(m) is not None:
                g[m] = round((g[m] or 0) + rec[m], 2)
        if rec.get("status"):
            g["status"] = rec["status"]
    return out, order


# ---------- 比对 ----------

def mk(kind, involved, claim, detail):
    name, level, action = TYPES[kind]
    return {"kind": kind, "type": name, "level": level, "involved": round(involved, 2),
            "claim": round(claim, 2), "detail": detail, "action": action}


def compare(o, s, rate, o_cols, s_cols):
    """o / s 是同一订单号在两边的汇总，可能有一边是 None。返回差异列表。"""
    if s is None:
        amount = o.get("amount")
        if amount is None:
            return [mk("no_amount", 0, 0, "订单表里有这笔，但金额是空的，算不出应结")]
        refund = o.get("refund") or 0.0
        status = o.get("status") or ""
        if amount > 0 and refund >= amount - TOL:
            return [mk("nosettle", amount, 0, f"订单已全额退款（实付 {money(amount)}，退款 {money(refund)}），不用结算")]
        if re.search(r"取消|关闭|未支付|待付款|未付款|作废", status):
            return [mk("nosettle", amount, 0, f"订单状态「{status}」，按状态不该结算；确认状态没错就不用追")]
        exp = round(amount - refund - (o.get("commission") or 0) - (o.get("freight") or 0), 2)
        note = "结算单里没有这个订单号"
        if o.get("commission") is None and o.get("freight") is None:
            note += "；订单表没有佣金/运费险列，应补按实付减退款估，实际可能还要扣佣金"
        return [mk("short", exp, exp, f"{note}；按订单算应结 {money(exp)}（实付 {money(amount)}，退款 {money(refund)}）")]

    amount = o.get("amount") if o.get("amount") is not None else s.get("amount")
    refund = o.get("refund") if o.get("refund") is not None else s.get("refund")
    refund = 0.0 if refund is None else refund
    commission = s.get("commission") if s.get("commission") is not None else o.get("commission")
    freight = s.get("freight") if s.get("freight") is not None else o.get("freight")
    settle = s.get("settle")
    if amount is None:
        return [mk("no_amount", 0, 0, "两边都没读到这笔的订单金额，算不出应结")]
    if settle is None:
        return [mk("no_settle_amt", amount, 0, "结算单里有这个订单号，但结算金额是空的")]

    issues = []
    expected = round(amount - refund - (commission or 0) - (freight or 0), 2)

    comm_issue = None
    if rate and commission is not None:
        want = round((amount - refund) * rate, 2)
        cd = round(commission - want, 2)
        if abs(cd) > TOL:
            comm_issue = mk("comm_up" if cd > 0 else "comm_down", abs(cd), cd,
                            f"按费率 {fmt_rate(rate)} 应扣 {money(want)}，账单扣 {money(commission)}，差 {cd:+.2f}")

    freight_issue = None
    if ("freight" in o_cols and "freight" in s_cols
            and o.get("freight") is not None and s.get("freight") is not None):
        fd = round(s["freight"] - o["freight"], 2)
        if abs(fd) > TOL:
            freight_issue = mk("freight", abs(fd), fd,
                               f"订单表运费险 {money(o['freight'])}，结算单扣 {money(s['freight'])}，差 {fd:+.2f}")

    refund_issue = None
    if refund > TOL:
        without_refund = round(amount - (commission or 0) - (freight or 0), 2)
        if abs(round(settle - without_refund, 2)) <= TOL and abs(round(expected - settle, 2)) > TOL:
            refund_issue = mk("refund", refund, refund,
                              f"订单退了 {money(refund)}，结算金额 {money(settle)} 没扣这笔；应结 {money(expected)}")

    residual = None
    if refund_issue is None:
        diff = round(expected - settle, 2)
        if abs(diff) > TOL:
            if comm_issue and comm_issue["kind"] != "comm_note" and abs(diff + comm_issue["claim"]) <= TOL + 0.001:
                comm_issue["kind"] = "comm_note"
                comm_issue["type"], comm_issue["level"], comm_issue["action"] = TYPES["comm_note"]
                comm_issue["claim"] = 0.0
                comm_issue["detail"] += "；到账金额已按正确佣金结算，不用补钱"
            elif freight_issue and freight_issue["kind"] != "freight_note" and abs(diff + freight_issue["claim"]) <= TOL + 0.001:
                freight_issue["kind"] = "freight_note"
                freight_issue["type"], freight_issue["level"], freight_issue["action"] = TYPES["freight_note"]
                freight_issue["claim"] = 0.0
                freight_issue["detail"] += "；到账金额没受影响"
            else:
                residual = mk("amt_short" if diff > 0 else "amt_over", abs(diff), diff,
                              f"应结 {money(expected)}，实结 {money(settle)}，差 {diff:+.2f}")

    for x in (refund_issue, comm_issue, freight_issue, residual):
        if x:
            issues.append(x)
    return issues


def orphan(s):
    settle = s.get("settle")
    inv = settle if settle is not None else 0.0
    detail = f"结算单里有这笔 {money(settle)}，订单表里找不到这个订单号"
    return mk("orphan", inv, 0, detail)


def summarize(issues):
    by = {}
    for it in issues:
        g = by.get(it["kind"])
        if g is None:
            name, level, action = TYPES[it["kind"]]
            g = by[it["kind"]] = {"kind": it["kind"], "type": name, "level": level, "action": action,
                                  "n": 0, "inv": 0.0, "claim": 0.0, "ret": 0.0}
        g["n"] += 1
        g["inv"] = round(g["inv"] + it["involved"], 2)
        if it["claim"] > 0:
            g["claim"] = round(g["claim"] + it["claim"], 2)
        else:
            g["ret"] = round(g["ret"] - it["claim"], 2)
    rows = sorted(by.values(), key=lambda g: TYPE_ORDER.get(g["kind"], 99))
    total = {"n": len(issues), "inv": round(sum(i["involved"] for i in issues), 2),
             "claim": round(sum(i["claim"] for i in issues if i["claim"] > 0), 2),
             "ret": round(sum(-i["claim"] for i in issues if i["claim"] < 0), 2)}
    return rows, total


# ---------- Word ----------

class Doc:
    def __init__(self):
        from docx import Document
        from docx.shared import Cm
        self.d = Document()
        sec = self.d.sections[0]
        sec.page_width, sec.page_height = Cm(21), Cm(29.7)
        sec.top_margin = sec.bottom_margin = Cm(2.2)
        sec.left_margin = sec.right_margin = Cm(2.4)

    def run(self, p, text, size=11, font="宋体", bold=False, color=None):
        from docx.oxml.ns import qn
        from docx.shared import Pt, RGBColor
        r = p.add_run("" if text is None else str(text))
        r.font.name = "Times New Roman"
        r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), font)
        r.font.size = Pt(size)
        r.bold = bold
        if color:
            r.font.color.rgb = RGBColor(*color)
        return r

    def p(self, text="", size=11, font="宋体", bold=False, center=False, before=0, after=2, color=None):
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.shared import Pt
        q = self.d.add_paragraph()
        f = q.paragraph_format
        f.line_spacing = 1.4
        f.space_before, f.space_after = Pt(before), Pt(after)
        if center:
            q.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if text:
            self.run(q, text, size, font, bold, color)
        return q

    def hint(self, text):
        return self.p(text, 9, color=(120, 120, 120))

    def h(self, text, size=13):
        q = self.p(text, size, "黑体", True, before=10, after=4)
        q.paragraph_format.keep_with_next = True
        return q

    def table(self, head, rows, widths, size=9.5):
        from docx.shared import Cm
        allr = ([head] if head else []) + rows
        t = self.d.add_table(rows=len(allr), cols=len(widths))
        t.style = "Table Grid"
        t.autofit = False
        for i, r in enumerate(allr):
            hd = bool(head) and i == 0
            for j, v in enumerate(r):
                c = t.cell(i, j)
                c.width = Cm(widths[j])
                c.paragraphs[0].text = ""
                self.run(c.paragraphs[0], v, size, "黑体" if hd else "宋体", hd)
        for j, w in enumerate(widths):
            t.columns[j].width = Cm(w)
        self.p(after=4)
        return t

    def save(self, out):
        self.d.save(str(out))


def report_docx(out, ctx):
    d = Doc()
    d.p("对账说明", 20, "黑体", True, center=True, after=2)
    d.p(f"订单表：{ctx['o_name']}（{ctx['o_n']} 笔）　｜　结算单：{ctx['s_name']}（{ctx['s_n']} 笔）"
        f"　｜　差异 {ctx['n_issue']} 笔　｜　应补 ¥{money(ctx['total']['claim'])}",
        9.5, color=(110, 110, 110), center=True, after=10)

    d.h("一、概览")
    for t in ctx["overview"]:
        d.p(t, 11, after=3)

    d.h("二、差异分类和金额")
    d.table(["差异类型", "笔数", "涉及金额", "应补", "应退/多收", "怎么处理"],
            ctx["sum_rows_doc"], [4.2, 1.3, 2.5, 2.5, 2.5, 3.2])
    d.hint("应补 = 平台少付、或多扣，要平台补给我们；应退/多收 = 我方多收、或少扣，下期冲抵。"
           "对不上（结算有、订单没有）的金额不算应补，先查来源。金额单位：元，阈值 0.01 元。")

    d.h("三、要平台补的单")
    if ctx["claims"]:
        d.p(f"共 {len(ctx['claims'])} 笔、合计 ¥{money(ctx['total']['claim'])}，按金额从大到小排；"
            "拿去开工单时把这份清单当附件。", 11)
        d.table(["#", "订单号", "类型", "应补金额", "依据"], ctx["claim_rows"], [1.0, 3.8, 4.4, 2.4, 4.6])
        if ctx["claim_more"]:
            d.hint(f"还有 {ctx['claim_more']} 笔没列在这里，见《对账差异表.xlsx》的「差异明细」。")
    else:
        d.p("没有需要平台补的单：少结、多扣、退款没冲减这几类这次都没查出来。")
    if ctx["returns"]:
        d.p(f"另有 {len(ctx['returns'])} 笔是平台多结或少扣、合计 ¥{money(ctx['total']['ret'])}，"
            "不要直接当收入，挂账后在下期结算冲抵：", 11, before=6)
        d.table(["#", "订单号", "类型", "应退/多收", "说明"], ctx["ret_rows"], [1.0, 3.8, 4.4, 2.4, 4.6])
        if len(ctx["returns"]) > 20:
            d.hint(f"还有 {len(ctx['returns']) - 20} 笔没列在这里，见《对账差异表.xlsx》的「差异明细」。")

    d.h("四、下一步怎么做")
    for i, t in enumerate(ctx["steps"], 1):
        d.p(f"{i}. {t}", 11, after=3)
    d.p("开工单可以直接复制这段：", 11, "黑体", True, before=6, after=2)
    d.p(ctx["script"], 10.5, color=(60, 60, 60), after=6)

    d.h("五、口径和没算的")
    for t in ctx["notes"]:
        d.p("· " + t)
    d.p()
    d.hint(DISCLAIM)
    d.save(out)


# ---------- Excel ----------

def report_xlsx(out, ctx):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    head_fill = PatternFill("solid", fgColor="DCE6F1")
    money_fmt = "#,##0.00"

    ws = wb.active
    ws.title = "差异汇总"
    ws["A1"] = "电商对账差异汇总"
    ws["A1"].font = Font(bold=True, size=13)
    ws["A2"] = (f"订单表：{ctx['o_name']}（{ctx['o_n']} 笔，金额合计 {money(ctx['o_amt'])} 元）")
    ws["A3"] = (f"结算单：{ctx['s_name']}（{ctx['s_n']} 笔，结算合计 {money(ctx['s_amt'])} 元）")
    ws["A4"] = (f"按订单号匹配 {ctx['matched']} 笔；差异 {ctx['n_issue']} 笔；"
                f"应补 {money(ctx['total']['claim'])} 元；佣金费率 {fmt_rate(ctx['rate'])}")
    head = ["差异类型", "笔数", "涉及金额（元）", "应补（元）", "应退/多收（元）", "怎么处理"]
    for j, h in enumerate(head, 1):
        c = ws.cell(6, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    r = 7
    for g in ctx["sum_rows"]:
        ws.cell(r, 1, g["type"])
        ws.cell(r, 2, g["n"]).alignment = Alignment(horizontal="center")
        ws.cell(r, 3, g["inv"]).number_format = money_fmt
        ws.cell(r, 4, g["claim"] or None).number_format = money_fmt
        ws.cell(r, 5, g["ret"] or None).number_format = money_fmt
        ws.cell(r, 6, g["action"])
        r += 1
    t = ctx["total"]
    ws.cell(r, 1, "合计").font = Font(bold=True)
    ws.cell(r, 2, t["n"]).alignment = Alignment(horizontal="center")
    for j, v in ((3, t["inv"]), (4, t["claim"]), (5, t["ret"])):
        c = ws.cell(r, j, v)
        c.number_format = money_fmt
        c.font = Font(bold=True)
    for j, w in enumerate([26, 7, 15, 14, 16, 46], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("差异明细")
    ws2["A1"] = "差异明细（差异金额正数 = 平台应补，负数 = 我方应退/下期冲抵）"
    ws2["A1"].font = Font(bold=True, size=12)
    ws2["A2"] = "金额单位：元；只列差超过 0.01 元的；「应有结算」按 实付 − 退款 − 佣金 − 运费险 算。"
    head2 = ["#", "订单号", "差异类型", "订单金额", "退款", "佣金/服务费", "运费险",
             "应有结算", "实际结算", "差异金额", "说明", "怎么处理"]
    for j, h in enumerate(head2, 1):
        c = ws2.cell(4, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    ws2.freeze_panes = "A5"
    for i, it in enumerate(ctx["issues"], 1):
        r = i + 4
        ws2.cell(r, 1, i).alignment = Alignment(horizontal="center")
        ws2.cell(r, 2, it["id"])
        ws2.cell(r, 3, it["type"])
        for j, k in ((4, "o_amt"), (5, "refund"), (6, "commission"), (7, "freight"),
                     (8, "expected"), (9, "settle"), (10, "claim")):
            if k == "claim" and it["kind"] == "orphan":
                continue
            v = it.get(k)
            if v is not None:
                ws2.cell(r, j, v).number_format = money_fmt
        ws2.cell(r, 11, it["detail"])
        ws2.cell(r, 12, it["action"])
    for j, w in enumerate([5, 24, 24, 12, 10, 13, 10, 12, 12, 12, 52, 34], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    ws3 = wb.create_sheet("对账底稿")
    ws3["A1"] = "对账底稿（两边按订单号汇总后逐笔比，结论「对得上」也要看一眼）"
    ws3["A1"].font = Font(bold=True, size=12)
    head3 = ["订单号", "状态", "订单金额", "退款", "佣金/服务费", "运费险",
             "应有结算", "实际结算", "差异金额", "结论"]
    for j, h in enumerate(head3, 1):
        c = ws3.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    ws3.freeze_panes = "A4"
    for i, it in enumerate(ctx["ledger"], 1):
        r = i + 3
        ws3.cell(r, 1, it["id"])
        ws3.cell(r, 2, it.get("status") or "")
        for j, k in ((3, "amount"), (4, "refund"), (5, "commission"), (6, "freight"),
                     (7, "expected"), (8, "settle"), (9, "claim")):
            if k == "claim" and it.get("expected") is None and it.get("settle") is not None:
                continue
            v = it.get(k)
            if v is not None:
                ws3.cell(r, j, v).number_format = money_fmt
        ws3.cell(r, 10, it["conclusion"])
    for j, w in enumerate([24, 10, 12, 10, 13, 10, 12, 12, 12, 40], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))


# ---------- 命令 ----------

def cmd_reconcile(a):
    of = hk.need_file(a.orders)
    sf = hk.need_file(a.settle)
    for f in (of, sf):
        if f.suffix.lower() not in (".xlsx", ".xlsm", ".csv"):
            raise hk.UserError(f"只认 .xlsx、.xlsm、.csv；{f.name} 老的 .xls 先用 Excel 另存为 .xlsx")

    rate = DEFAULT_RATE if a.rate is None else a.rate
    if rate > 1:
        rate = rate / 100
    if not 0 <= rate <= 1:
        raise hk.UserError("--rate 写成 0.05 或 5 都表示 5%；不核对佣金就写 --rate 0")

    O = load_table(of, a.order_sheet, "order")
    S = load_table(sf, a.settle_sheet, "settle")
    if "id" not in O["cols"]:
        raise hk.UserError(f"订单表没认出订单号列。表头是：{'、'.join(str(h) for h in O['headers'] if str(h or '').strip())[:120]}。"
                           "把订单号那列的表头改成「订单号」「子订单号」或「交易单号」再跑")
    if "id" not in S["cols"]:
        raise hk.UserError(f"结算单没认出订单号列。表头是：{'、'.join(str(h) for h in S['headers'] if str(h or '').strip())[:120]}。"
                           "把订单号那列的表头改成「订单号」「子订单号」或「交易单号」再跑")
    if "amount" not in O["cols"] and "settle" not in O["cols"]:
        raise hk.UserError("订单表没认出金额列：表头写「实付金额」「支付金额」「订单金额」或「金额」")
    if "settle" not in S["cols"]:
        raise hk.UserError("结算单没认出结算金额列：表头写「结算金额」「应结金额」「到账金额」或「应结」")

    o_idx, o_order = group(O["recs"])
    s_idx, s_order = group(S["recs"])
    o_cols, s_cols = O["cols"], S["cols"]

    issues, ledger = [], []
    matched = short_n = orphan_n = 0

    def merge(o, s):
        """两边合并后的口径：金额优先订单表，佣金/运费险优先结算单（实际扣的）"""
        s = s or {}
        pick = lambda k: s.get(k) if s.get(k) is not None else o.get(k)
        amount = o.get("amount") if o.get("amount") is not None else s.get("amount")
        refund = o.get("refund") if o.get("refund") is not None else s.get("refund")
        commission, freight = pick("commission"), pick("freight")
        expected = None
        if amount is not None:
            expected = round(amount - (refund or 0) - (commission or 0) - (freight or 0), 2)
        return {"o_amt": amount, "refund": refund, "commission": commission,
                "freight": freight, "expected": expected}

    for k in o_order:
        o = o_idx[k]
        s = s_idx.get(k)
        if s is None:
            short_n += 1
        else:
            matched += 1
        got = compare(o, s, rate, o_cols, s_cols)
        claim = round(sum(x["claim"] for x in got), 2)
        m = merge(o, s)
        settle = None if s is None else s.get("settle")
        issues += [dict(x, id=o["id"], settle=settle, claim=claim, **m) for x in got]
        ledger.append({"id": o["id"], "status": o.get("status"), "amount": m["o_amt"],
                       "refund": m["refund"], "commission": m["commission"], "freight": m["freight"],
                       "expected": m["expected"], "settle": settle, "claim": claim,
                       "conclusion": "、".join(dict.fromkeys(x["type"] for x in got)) or "对得上"})
    for k in s_order:
        if k in o_idx:
            continue
        orphan_n += 1
        s = s_idx[k]
        it = orphan(s)
        it.update({"id": s["id"], "o_amt": None, "refund": None, "commission": s.get("commission"),
                   "freight": s.get("freight"), "expected": None, "settle": s.get("settle"), "claim": 0.0})
        issues.append(it)
        ledger.append({"id": s["id"], "status": s.get("status"), "amount": None, "refund": None,
                       "commission": s.get("commission"), "freight": s.get("freight"), "expected": None,
                       "settle": s.get("settle"), "claim": 0.0, "conclusion": it["type"]})

    issues.sort(key=lambda x: (TYPE_ORDER.get(x["kind"], 99), -abs(x["claim"]), x["id"]))
    sum_rows, total = summarize(issues)

    o_amt = round(sum(g["amount"] for g in o_idx.values() if g.get("amount") is not None), 2)
    s_amt = round(sum(g["settle"] for g in s_idx.values() if g.get("settle") is not None), 2)
    o_n, s_n = len(O["recs"]), len(S["recs"])

    # ---- 控制台 ----
    def roles_text(T):
        return "　".join(f"{ROLE_NAME[r]}={T['headers'][T['cols'][r]]}" for r in ROLE_ORDER if r in T["cols"])
    print(f"读到：订单表 {of.name}（sheet：{O['sheet']}，表头第 {O['hrow'] + 1} 行，{o_n} 笔，金额合计 {money(o_amt)} 元）")
    print(f"      结算单 {sf.name}（sheet：{S['sheet']}，表头第 {S['hrow'] + 1} 行，{s_n} 笔，结算合计 {money(s_amt)} 元）")
    print("认出：订单表 " + roles_text(O))
    print("      结算单 " + roles_text(S))
    for T in (O, S):
        if T["truncated"]:
            print(f"注意：{T['name']}超过 {MAX_ROWS:,} 行，只读了前 {MAX_ROWS:,} 行；先按月拆成几张再跑")
    print(f"匹配：{matched} 笔对得上；订单有结算没有 {short_n} 笔；结算有订单没有 {orphan_n} 笔")
    print(f"佣金费率：{fmt_rate(rate)}" + ("（--rate 改；不同类目、活动期费率不一样的话，佣金差异先当参考）"
                                          if rate else "（--rate 0，跳过佣金核对）"))
    for nm, T in (("订单表", O), ("结算单", S)):
        if T["blank"]:
            print(f"注意：{nm}有 {len(T['blank'])} 行没有订单号（第 {'、'.join(str(x) for x in T['blank'][:5])} 行），已跳过")
        bad = [(r, v) for r, cells in T["nonnum"].items() for v in cells]
        if bad:
            print(f"注意：{nm}有 {len(bad)} 个金额不是数字（如第 {bad[0][0]} 行「{bad[0][1]}」），按空值处理")
        dup = [g["id"] for g in (o_idx if nm == "订单表" else s_idx).values() if g["n"] > 1]
        if dup:
            print(f"注意：{nm}有 {len(dup)} 个订单号出现多行（{'、'.join(dup[:5])}），金额已加总")
    if "refund" not in o_cols and "refund" not in s_cols:
        print("注意：两边都没有退款列，退款没冲减查不出来，应结按不退款算，结果只能当参考")
    if "commission" not in o_cols and "commission" not in s_cols:
        print("注意：两边都没有佣金/服务费列，佣金核对跳过，应结里也没扣佣金")
    if "freight" not in s_cols:
        print("注意：结算单没有运费险列，运费险差异查不出来")
    print()

    print(f"== 差异 {len(issues)} 笔 ==")
    if issues:
        for it in issues[:20]:
            tag = "应补" if it["claim"] > 0 else ("应退" if it["claim"] < 0 else "涉及")
            amt = abs(it["claim"]) if it["claim"] else it["involved"]
            print(f"{it['level']} {it['type']}　{it['id']}　{tag} {money(amt)}")
            print(f"   {it['detail']}")
        if len(issues) > 20:
            print(f"……其余 {len(issues) - 20} 笔见《对账差异表.xlsx》")
    else:
        print("没有查出差异：按订单号能对上，金额、佣金、退款、运费险都在 0.01 元以内。")
    print(f"\n合计：应补 {money(total['claim'])} 元，应退/多收 {money(total['ret'])} 元"
          + (f"，对不上待查 {money(sum(g['inv'] for g in sum_rows if g['kind'] == 'orphan'))} 元" if orphan_n else ""))
    if total["claim"] and o_amt:
        print(f"应补占订单金额 {total['claim'] / o_amt * 100:.2f}%")

    comm_n = sum(1 for i in issues if i["kind"] in ("comm_up", "comm_down", "comm_note"))
    if rate and matched >= 3 and comm_n >= max(3, matched * 0.3):
        print(f"⚠ 有 {comm_n} 笔佣金对不上、占匹配订单的三成以上：先确认 --rate 是不是平台的真实费率"
              "（类目费率、活动费率、是否含税都会不一样），再当差异追。")

    # ---- 出文件 ----
    claims = [i for i in issues if i["claim"] > TOL]
    claims.sort(key=lambda x: -x["claim"])
    returns = [i for i in issues if i["claim"] < -TOL]
    returns.sort(key=lambda x: x["claim"])

    notes = [
        f"按订单号精确匹配（忽略空格和大小写）；两边写法不一致的（多了 -、少一位）会被当成两笔。",
        f"金额差阈值 0.01 元：两边差小于等于 0.01 元的不算差异。",
        f"佣金按 {fmt_rate(rate)} 统一算，基数是「实付 − 退款」；不同类目、活动期费率不同的话，这类差异先当参考。"
        if rate else "本次没核对佣金费率（--rate 0）。",
        "佣金/服务费取结算单的值，结算单没有这一列时才用订单表的；运费险同理。",
        "退款取订单表的退款金额；订单表没有退款列时，退款没冲减、应结金额都算不准。",
        "同一订单号出现多行时按订单号加总（拆单、分次打款适用）；如果是重复导入，先用 check 去重。",
        "没算：税、平台补贴、优惠券分摊、跨店满减、积分抵扣、跨境汇率、账期利息，这些要拿平台账单另行核对。",
    ]
    if "refund" not in o_cols and "refund" not in s_cols:
        notes.append("两边都没有退款列：退款没冲减查不出来，应结金额按不退款算，结果只能当参考。")
    if "commission" not in s_cols and "commission" not in o_cols:
        notes.append("两边都没有佣金/服务费列：佣金核对跳过，应结金额里也没扣佣金。")
    if "freight" not in s_cols:
        notes.append("结算单没有运费险列：运费险差异查不出来。")

    steps = [
        "先自己复核三件事：两份表是不是同一个店铺、同一个结算期间；导出时间是否一致（结算单通常滞后 1–15 天，"
        "账期没到的单会被误判成少结）；金额是含税还是不含税、有没有把优惠券算进去。",
        "按类型处理：少结先查「待结算/账期未到」，过了账期再开单；对不上先查是不是别的店铺、预售尾款、补差价单；"
        "佣金拿合同费率和活动费率对，费率不同先调口径；退款没冲减要退款明细和冲减时点，跨月退款常在下期冲回；"
        "运费险对保单号和承保笔数；金额差先排除优惠券分摊、平台补贴、积分抵扣。",
        "开工单带上：订单号清单（把《对账差异表.xlsx》当附件）、订单和结算单截图、后台导出原文件、差异金额合计、"
        "合同费率那几页。一张工单只放一类问题，平台处理得快。",
        "账务上：差异先记「应收平台款／待查差异」，不要直接冲收入；确认收不回来的再转损失，并注明是哪一期。"
        "多结、少扣的挂「应付平台款」，下期冲抵。",
        "下次对账：把这次确认的费率、账期、不结算规则（取消、全额退款）写进模板；设阈值——单笔 1 元以下、"
        "差异率 0.1% 以下的不追，省得每期都在几毛钱上耗。",
    ]
    script = (f"我方核对本期结算单，发现 {len(issues)} 笔差异、合计应补 ¥{money(total['claim'])}，主要为："
              + "、".join(f"{g['type']} {g['n']} 笔 ¥{money(g['claim'])}"
                          for g in sum_rows if g["claim"] > TOL)
              + "。订单号和明细见附件，请协助核实，并在下期结算补付或冲抵。")

    overview = [
        f"订单表读到 {o_n} 笔、金额合计 ¥{money(o_amt)}；结算单 {s_n} 笔、结算合计 ¥{money(s_amt)}；"
        f"按订单号对上 {matched} 笔。",
    ]
    if issues:
        overview.append(f"查出差异 {len(issues)} 笔：" + "、".join(
            f"{g['type']} {g['n']} 笔 ¥{money(g['inv'])}" for g in sum_rows) + "。")
        overview.append(f"其中要平台补的 {len(claims)} 笔、合计 ¥{money(total['claim'])}"
                        + (f"，占订单金额的 {total['claim'] / o_amt * 100:.2f}%" if o_amt else "")
                        + (f"；平台多结或少扣 {len(returns)} 笔 ¥{money(total['ret'])}，挂账下期冲抵" if returns else "")
                        + (f"；对不上待查 {orphan_n} 笔" if orphan_n else "") + "。")
        lead = [g for g in sum_rows if g["kind"] in ("short", "refund", "comm_up", "amt_short")]
        if lead:
            overview.append("先处理这几类：" + "、".join(f"{g['type']} {g['n']} 笔" for g in lead)
                            + "——都是平台该补的钱，别的类型先核实口径。")
    else:
        overview.append("没有查出差异：按订单号能对上，金额、佣金、退款、运费险都在 0.01 元以内。"
                        "这不代表平台一定没算错，还要看账期和未结算的单。")

    sum_rows_doc = [[g["type"], str(g["n"]), money(g["inv"]), money(g["claim"]) if g["claim"] else "—",
                     money(g["ret"]) if g["ret"] else "—", g["action"]] for g in sum_rows]
    sum_rows_doc.append(["合计", str(total["n"]), money(total["inv"]), money(total["claim"]),
                         money(total["ret"]), ""])
    claim_rows = [[str(i + 1), it["id"], it["type"], money(it["claim"]),
                   it["detail"][:60] + ("…" if len(it["detail"]) > 60 else "")] for i, it in enumerate(claims[:50])]
    ret_rows = [[str(i + 1), it["id"], it["type"], money(-it["claim"]),
                 it["detail"][:60] + ("…" if len(it["detail"]) > 60 else "")] for i, it in enumerate(returns[:20])]

    ctx = {"o_name": of.name, "s_name": sf.name, "o_n": o_n, "s_n": s_n, "o_amt": o_amt, "s_amt": s_amt,
           "matched": matched, "n_issue": len(issues), "rate": rate, "total": total,
           "sum_rows": sum_rows, "sum_rows_doc": sum_rows_doc, "issues": issues, "ledger": ledger,
           "claims": claims, "claim_rows": claim_rows, "claim_more": max(len(claims) - 50, 0),
           "returns": returns, "ret_rows": ret_rows, "overview": overview,
           "steps": steps, "script": script, "notes": notes}

    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xlsx_out = hk.new_path(outdir / "对账差异表.xlsx")
    docx_out = hk.new_path(outdir / "对账说明.docx")
    report_xlsx(xlsx_out, ctx)
    report_docx(docx_out, ctx)

    print("\n已出：")
    print(f"  {xlsx_out}")
    print(f"  {docx_out}")
    print("\n下一步：先按《对账说明》第四部分复核账期和口径，再把「要平台补的单」拿去开工单；"
          "结算截图/PDF 认成表交给 hopkit-table-scan，汇报 PPT 交给 hopkit-report-ppt。")
    print("\n" + DISCLAIM)
    return 0


def cmd_check(a):
    f = hk.need_file(a.file)
    if f.suffix.lower() not in (".xlsx", ".xlsm", ".csv"):
        raise hk.UserError("只认 .xlsx、.xlsm、.csv；老的 .xls 先用 Excel 另存为 .xlsx")
    T = load_table(f, getattr(a, "sheet", None), a.kind)
    kind = T["kind"] = a.kind or T["kind"]
    cols = T["cols"]
    headers = T["headers"]
    print(f"检查：{f.name}（sheet：{T['sheet']}，表头第 {T['hrow'] + 1} 行，数据 {len(T['recs'])} 行）")
    if T["truncated"]:
        print(f"⚠ 这张表超过 {MAX_ROWS:,} 行，只读了前 {MAX_ROWS:,} 行；先按月拆开再跑。")
    if kind == "order":
        print(f"类型：订单表（按列名和文件名判断，可用 --kind 指定；金额合计 {money(sum(r.get('amount') or 0 for r in T['recs']))} 元）")
    else:
        print(f"类型：结算单（按列名和文件名判断，可用 --kind 指定；结算合计 {money(sum(r.get('settle') or 0 for r in T['recs']))} 元）")
    print("认出的列：" + ("　".join(f"{ROLE_NAME[r]}={headers[cols[r]]}" for r in ROLE_ORDER if r in cols)
                          or "一列都没认出来"))
    print()
    issues = []
    if T["hrow"] > 0:
        print(f"· 表头在第 {T['hrow'] + 1} 行，前面 {T['hrow']} 行当作标题跳过了；如果是两行表头，合并成一行更稳。\n")

    if "id" not in cols:
        issues.append(("✘", "没认出订单号列",
                       "把订单号那列的表头改成「订单号」「子订单号」或「交易单号」；一单多件用子订单号，别用父订单号。"))
    need, need_name = ("amount", "金额") if kind == "order" else ("settle", "结算金额")
    if need not in cols:
        issues.append(("✘", f"没认出{need_name}列",
                       "订单表写「实付金额」「支付金额」「订单金额」；结算单写「结算金额」「应结金额」「到账金额」。"
                       "单位写进表头，如「结算金额（元）」。"))
    if kind == "order" and "refund" not in cols:
        issues.append(("⚠", "没认出退款列，退款没冲减查不出来",
                       "加一列「退款金额」，没退款写 0；退款为空的按 0 算，会把退过的单算成多结。"))
    if kind == "order" and "commission" not in cols:
        issues.append(("·", "没认出佣金/服务费列",
                       "有就加一列「平台佣金」或「服务费」，用来核对费率；没有的话佣金只从结算单取。"))
    if kind == "settle" and "commission" not in cols:
        issues.append(("·", "结算单没认出佣金/服务费列，佣金核对做不了",
                       "把扣费那列的表头改成「平台佣金」「服务费」或「平台扣费」。"))
    if "freight" not in cols:
        issues.append(("·", "没认出运费险列",
                       "有运费险就加一列「运费险」；没有的话运费险差异查不出来。"))
    if kind == "order" and "status" not in cols:
        issues.append(("·", "没认出状态列",
                       "加一列「订单状态」，用来判断取消、关闭、全额退款的单该不该结算。"))

    if T["blank"]:
        issues.append(("⚠", f"有 {len(T['blank'])} 行没有订单号（第 "
                             f"{'、'.join(str(x) for x in T['blank'][:5])}{' 等' if len(T['blank']) > 5 else ''} 行）",
                       "补上订单号；如果是合计行，删掉或挪到单独的表里，否则这几行的金额不参与对账。"))

    dup = [(g["id"], g["n"]) for g in group(T["recs"])[0].values() if g["n"] > 1]
    if dup:
        issues.append(("⚠", f"{len(dup)} 个订单号重复："
                           + "、".join(f"{i}（{n} 行）" for i, n in dup[:5]) + (" 等" if len(dup) > 5 else ""),
                       "订单表一个订单多行，可能是按商品拆的行（金额会自动加总），也可能是导入了两遍："
                       "拿订单数核一下，确认是重复导入就删掉多余的那份。" if kind == "order"
                       else "结算单一个订单号多行，可能是分次打款，对账时会加总；如果是重复导入，先删掉重复的那份。"))

    for role in MONEY:
        if role not in cols:
            continue
        bad = T["nonnum"][role]
        if bad:
            issues.append(("⚠", f"{ROLE_NAME[role]}列有 {len(bad)} 个不是数字（第 "
                                 f"{'、'.join(str(x[0]) for x in bad[:5])} 行，如「{bad[0][1]}」）",
                           "去掉「元」「万」「，」「—」这些字符，只留数字；负数用 -1200 或 (1200)。"
                           "这些格子对账时按空值处理。"))

    bad_rows = {x[0] for x in T["nonnum"][need]}
    empty = [r["row"] for r in T["recs"] if r.get(need) is None and r["row"] not in bad_rows]
    if empty:
        issues.append(("⚠", f"{need_name}列有 {len(empty)} 个空格子（第 {'、'.join(str(x) for x in empty[:5])} 行）",
                       "补上原数；确实没有的写 0 并备注原因，留空会被当成缺数据，这笔就没法对。"))

    neg = [(r["row"], k, r[k]) for r in T["recs"] for k in ("amount", "settle", "refund", "commission", "freight")
           if r.get(k) is not None and r[k] < 0]
    if neg:
        issues.append(("⚠", f"有 {len(neg)} 个负数（第 {'、'.join(str(x[0]) for x in neg[:5])} 行）",
                       "退款用正数写「退款金额」；平台导出是负数的话先取绝对值再对账，"
                       "否则应结金额会被加回去。"))

    over = [r["row"] for r in T["recs"]
            if r.get("refund") is not None and r.get("amount") is not None and r["refund"] > r["amount"] + TOL]
    if over:
        issues.append(("⚠", f"{len(over)} 行退款大于实付（第 {'、'.join(str(x) for x in over[:5])} 行）",
                       "确认是不是多单合并退款、或者退款金额填错了；对账时会算成负的应结。"))

    zero = [r["row"] for r in T["recs"] if r.get(need) == 0]
    if zero:
        issues.append(("·", f"有 {len(zero)} 行{need_name}是 0（第 {'、'.join(str(x) for x in zero[:5])} 行）",
                       "确认是真的 0（全额退款、优惠抵扣完），还是漏填。"))

    if T["num_ids"]:
        issues.append(("⚠", f"有 {T['num_ids']} 个订单号被 Excel 存成了数字",
                       "长订单号（超过 15 位）存成数字会丢精度，尾部变成 0，和结算单就对不上。"
                       "把订单号列设成「文本」再粘贴或导入。"))

    for lv, title, fix in issues:
        print(f"{lv} {title}")
        print(f"   怎么补：{fix}\n")
    if not issues:
        print("✔ 没查出明显问题，可以直接 reconcile。")
    else:
        bad_n = sum(1 for x in issues if x[0] == "✘")
        warn_n = sum(1 for x in issues if x[0] == "⚠")
        if not bad_n and not warn_n:
            print("✔ 没查出明显问题（上面只是提示），可以直接 reconcile。")
        else:
            print(f"共 {len(issues)} 条：✘ {bad_n} 条必须先改，⚠ {warn_n} 条留意。"
                  "改完再跑：reconcile 订单.xlsx 结算单.xlsx")
    return 0


SAMPLE_ORDERS = [
    # 订单号, 实付, 退款, 佣金, 运费险, 状态
    ("DD20251101001", 1299.00, 0.00, 64.95, 0.00, "已结算"),
    ("DD20251101002", 2680.00, 0.00, 134.00, 8.00, "已发货"),        # 少结：结算单里没有
    ("DD20251101003", 458.00, 58.00, 20.00, 0.00, "部分退款"),
    ("DD20251101004", 1560.00, 0.00, 78.00, 6.00, "已结算"),         # 金额差：少结 100
    ("DD20251101005", 1200.00, 300.00, 45.00, 0.00, "部分退款"),     # 退款没冲减：多结 300
    ("DD20251101006", 3200.00, 0.00, 160.00, 10.00, "交易成功"),
    ("DD20251101007", 90.00, 0.00, 4.50, 0.00, "已结算"),
    ("DD20251101008", 599.00, 0.00, 29.95, 5.00, "已收货"),
    ("DD20251101009", 2199.00, 0.00, 109.95, 8.00, "已结算"),
    ("DD20251101010", 880.00, 0.00, 44.00, 0.00, "交易成功"),
    ("DD20251101011", 45.00, 0.00, 2.25, 0.00, "已结算"),
    ("DD20251101012", 1688.00, 0.00, 84.40, 0.00, "已收货"),
]

# 结算单：(订单号, 结算金额, 佣金, 运费险)；少结的那笔不出现，末尾多一笔对不上的
SAMPLE_SETTLE = [
    ("DD20251101001", 1234.05, 64.95, 0.00),
    ("DD20251101003", 380.00, 20.00, 0.00),
    ("DD20251101004", 1376.00, 78.00, 6.00),
    ("DD20251101005", 1155.00, 45.00, 0.00),
    ("DD20251101006", 3030.00, 160.00, 10.00),
    ("DD20251101007", 85.50, 4.50, 0.00),
    ("DD20251101008", 564.05, 29.95, 5.00),
    ("DD20251101009", 2081.05, 109.95, 8.00),
    ("DD20251101010", 836.00, 44.00, 0.00),
    ("DD20251101011", 42.75, 2.25, 0.00),
    ("DD20251101012", 1603.60, 84.40, 0.00),
    ("DD20251101099", 1990.00, 99.50, 0.00),   # 对不上：订单表里没有
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill

    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    o_out = hk.new_path(outdir / "订单示例.xlsx")
    s_out = hk.new_path(outdir / "结算示例.xlsx")
    head_fill = PatternFill("solid", fgColor="DCE6F1")

    wb = Workbook()
    ws = wb.active
    ws.title = "订单"
    ws["A1"] = "示例订单表（数字是编的，只用来试 reconcile / check）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["订单号", "实付金额", "退款金额", "平台佣金", "运费险", "订单状态"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(SAMPLE_ORDERS, 3):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            if 2 <= j <= 5:
                c.number_format = "#,##0.00"
    for j, w in enumerate([24, 12, 12, 12, 10, 12], 1):
        ws.column_dimensions[ws.cell(2, j).column_letter].width = w
    ws.freeze_panes = "A3"

    wb2 = Workbook()
    ws2 = wb2.active
    ws2.title = "结算"
    ws2["A1"] = "示例结算单（和订单表是同一期，故意留了 4 处差异）"
    ws2["A1"].font = Font(bold=True, size=12)
    head2 = ["订单号", "结算金额", "平台佣金", "运费险"]
    for j, h in enumerate(head2, 1):
        c = ws2.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(SAMPLE_SETTLE, 3):
        for j, v in enumerate(row, 1):
            c = ws2.cell(i, j, v)
            if 2 <= j <= 4:
                c.number_format = "#,##0.00"
    for j, w in enumerate([24, 12, 12, 10], 1):
        ws2.column_dimensions[ws2.cell(2, j).column_letter].width = w
    ws2.freeze_panes = "A3"

    wb.save(str(o_out))
    wb2.save(str(s_out))
    print(f"已存：{o_out}")
    print(f"已存：{s_out}")
    print("这两份是同一个店铺、同一结算期的数，故意留了 4 处差异：")
    print("  · DD20251101002 订单有、结算单没有（少结 2,538.00）")
    print("  · DD20251101099 结算单有、订单表没有（对不上 1,990.00）")
    print("  · DD20251101004 结算金额比应结少 100.00（金额差）")
    print("  · DD20251101005 退了 300.00 但结算金额没扣（退款没冲减，多结 300.00）")
    print("\n接着跑：check 订单示例.xlsx　和　reconcile 订单示例.xlsx 结算示例.xlsx")
    print("佣金按 5% 算（默认 --rate 0.05），示例里的佣金都是按 5% 算对的。")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读订单表、结算单，能写差异 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '?')}：能写对账说明 Word")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="dz.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("reconcile", help="按订单号核对订单表和结算单，出差异表和对账说明")
    c.add_argument("orders", help="订单表（.xlsx / .xlsm / .csv）")
    c.add_argument("settle", help="结算单")
    c.add_argument("--rate", type=float, default=DEFAULT_RATE,
                   help="平台佣金费率，0.05 或 5 都表示 5%%；写 0 跳过佣金核对（默认 0.05）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c.add_argument("--order-sheet", help="订单表用哪一张工作表")
    c.add_argument("--settle-sheet", help="结算单用哪一张工作表")

    c = s.add_parser("check", help="数据质量检查：缺列、订单号空/重复、金额非数字、退款列缺失")
    c.add_argument("file")
    c.add_argument("--sheet", help="Excel 里第几张表")
    c.add_argument("--kind", choices=("order", "settle"), help="按订单表还是结算单检查（默认按列名和文件名判断）")

    c = s.add_parser("sample", help="造两份示例：订单示例.xlsx、结算示例.xlsx")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    return hk.run(p, {"reconcile": cmd_reconcile, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
