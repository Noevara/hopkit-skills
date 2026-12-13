"""财务报表体检：读资产负债表、利润表、现金流量表（Excel，元/万元自动换算），
查三表勾稽、算比率和趋势、标造假信号，出「财报体检.xlsx」（勾稽、比率、信号、总分）
和「问题清单.docx」。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import re
import sys
import unicodedata
from datetime import date, datetime
from pathlib import Path

import hk_route as hk

TOL = 1.0
DISCLAIM = ("本报告只按表里的数字做交叉核对和比率判断，是排查线索的参考，不构成审计意见。"
            "没有做账证核对、函证、盘点，也没看明细账、合同和银行流水；要出审计报告，请找会计师事务所。")

# ---------- 显示 ----------

def dw(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n, right=False):
    s = "" if s is None else str(s)
    k = max(n - dw(s), 0)
    return " " * k + s if right else s + " " * k


def print_table(head, rows, align=None):
    widths = [max([dw(h)] + [dw(r[i]) for r in rows]) for i, h in enumerate(head)]
    print("  ".join(pad(h, widths[i]) for i, h in enumerate(head)))
    print("  ".join("-" * w for w in widths))
    for r in rows:
        print("  ".join(pad(v, widths[i], right=(align[i] == "r" if align else i > 0))
                        for i, v in enumerate(r)))


def money(x):
    return "—" if x is None else f"{x:,.0f}"


def sgn(x):
    return "—" if x is None else f"{x:+,.0f}"


def pct(x, nd=1):
    return "—" if x is None else f"{x * 100:.{nd}f}%"


def pp(x):
    return "—" if x is None else f"{x * 100:+.1f} 个百分点"


def days(x):
    return "—" if x is None else f"{x:.1f} 天"


def trunc(s, n=46):
    s = str(s or "").replace("\n", " ")
    return s if dw(s) <= n else s[: max(n // 2 - 2, 4)] + "…"


# ---------- 科目名和数字 ----------

TRANS = str.maketrans({"（": "(", "）": ")", "：": ":", "　": " ", "，": ",", "％": "%"})


def clean_name(s):
    """科目名容错：全半角括号、空格、「其中：」「减：」、编号、「（或股本）」这类注解。"""
    s = str(s or "").translate(TRANS)
    s = re.sub(r"\s+", "", s)
    s = s.rstrip(":")
    s = re.sub(r"^[（(]?[一二三四五六七八九十百0-9]+[）)、.．]", "", s)
    s = re.sub(r"^(其中|减|加|加计|减计|调整后)[:]?", "", s)
    s = re.sub(r"\([^)]*\)", "", s)
    return s.replace(":", "")


def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    if isinstance(v, (datetime, date)):
        return None
    s = str(v).strip()
    if not s:
        return None
    s = s.replace(",", "").replace("，", "").replace("￥", "").replace("¥", "").replace("$", "")
    s = s.replace("　", " ").replace(" ", "")
    s = s.replace("（", "(").replace("）", ")")
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    s = s.replace("人民币", "").replace("元", "")
    if s.startswith("负"):
        neg = True
        s = s[1:]
    if s in ("", "-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--"):
        return None
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)%", s)
    if m:
        return float(m.group(1)) / 100
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)万", s)
    if m:
        return float(m.group(1)) * 1e4
    if not re.fullmatch(r"[+-]?\d+(?:\.\d+)?", s):
        return None
    x = float(s)
    return -x if neg else x


def unit_factor(s):
    s = str(s or "")
    if "亿元" in s:
        return 1e8
    if "万元" in s:
        return 1e4
    if "千元" in s:
        return 1e3
    if "元" in s:
        return 1.0
    return None


def parse_pct(s):
    if s is None:
        return None
    t = str(s).strip().replace("%", "")
    try:
        x = float(t)
    except ValueError:
        raise hk.UserError(f"「{s}」不是数字：同行毛利率写 35 或 35%（表示 35%）")
    return x / 100 if x > 1 else x


# ---------- 科目别名 ----------

BS = {
    "cash": ("货币资金", "货币资金合计", "现金及银行存款", "库存现金及银行存款"),
    "ar": ("应收账款", "应收帐款", "应收账款净额", "应收账款合计"),
    "note_ar": ("应收票据",),
    "oar": ("其他应收款", "其他应收款项", "其他应收款合计"),
    "prepay": ("预付款项", "预付账款", "预付款"),
    "inventory": ("存货", "存货净额", "存货合计"),
    "other_ca": ("其他流动资产", "一年内到期的非流动资产"),
    "trade_fa": ("交易性金融资产", "以公允价值计量且其变动计入当期损益的金融资产"),
    "contract_asset": ("合同资产",),
    "rou": ("使用权资产",),
    "dt_asset": ("递延所得税资产",),
    "other_nca": ("其他非流动资产",),
    "ca_total": ("流动资产合计", "流动资产总计", "流动资产小计"),
    "fa": ("固定资产", "固定资产净额", "固定资产合计"),
    "cip": ("在建工程",),
    "ia": ("无形资产", "无形资产净额"),
    "lt_equity": ("长期股权投资",),
    "nca_total": ("非流动资产合计", "非流动资产总计", "非流动资产小计"),
    "assets_total": ("资产总计", "资产合计", "资产总额"),
    "st_loan": ("短期借款", "短期借入款"),
    "ap": ("应付账款", "应付帐款", "应付账款合计"),
    "advance": ("预收款项", "预收账款", "合同负债"),
    "due_1y": ("一年内到期的非流动负债",),
    "deferred_inc": ("递延收益",),
    "payroll": ("应付职工薪酬", "应付工资", "应付职工薪酬合计"),
    "tax_pay": ("应交税费", "应交税金", "应交税费合计"),
    "oap": ("其他应付款", "其他应付款项", "其他应付款合计"),
    "cl_total": ("流动负债合计", "流动负债总计", "流动负债小计"),
    "lt_loan": ("长期借款",),
    "bond": ("应付债券",),
    "dt_liab": ("递延所得税负债",),
    "provision": ("预计负债",),
    "ncl_total": ("非流动负债合计", "非流动负债总计", "非流动负债小计"),
    "liab_total": ("负债合计", "负债总计", "负债总额"),
    "capital": ("实收资本", "股本", "实收资本或股本", "注册资本"),
    "surplus": ("盈余公积", "法定盈余公积", "盈余公积合计"),
    "capital_reserve": ("资本公积", "资本公积金"),
    "oci": ("其他综合收益",),
    "treasury": ("库存股",),
    "retained": ("未分配利润", "未分配利润合计", "累计未分配利润"),
    "equity_total": ("所有者权益合计", "股东权益合计", "所有者权益总计", "股东权益总计"),
    "le_total": ("负债和所有者权益总计", "负债及所有者权益总计", "负债和股东权益总计",
                 "负债及股东权益总计", "负债与所有者权益总计", "负债和所有者权益合计"),
}

IS = {
    "revenue": ("营业收入", "营业总收入", "主营业务收入", "营业收入合计", "销售收入"),
    "cost": ("营业成本", "主营业务成本", "营业成本合计"),
    "tax_sur": ("税金及附加", "营业税金及附加", "营业税金"),
    "sell_exp": ("销售费用", "营业费用"),
    "admin_exp": ("管理费用",),
    "rd_exp": ("研发费用",),
    "fin_exp": ("财务费用",),
    "other_income": ("其他收益",),
    "invest_income": ("投资收益",),
    "fv_change": ("公允价值变动收益",),
    "credit_loss": ("信用减值损失",),
    "asset_loss": ("资产减值损失",),
    "disposal": ("资产处置收益",),
    "op_profit": ("营业利润", "营业利润合计"),
    "nonop_income": ("营业外收入",),
    "nonop_exp": ("营业外支出",),
    "total_profit": ("利润总额", "税前利润", "利润总额合计"),
    "income_tax": ("所得税费用", "所得税", "所得税费"),
    "net_profit": ("净利润", "净利润合计", "税后利润"),
}

CF = {
    "cash_sales": ("销售商品、提供劳务收到的现金", "销售商品提供劳务收到的现金",
                   "销售商品、提供劳务收到的现金净额", "销售商品收到的现金"),
    "op_in": ("经营活动现金流入小计",),
    "op_out": ("经营活动现金流出小计",),
    "op_net": ("经营活动产生的现金流量净额", "经营活动现金流量净额", "经营活动净现金流量",
               "经营活动产生的现金流净额"),
    "inv_net": ("投资活动产生的现金流量净额", "投资活动现金流量净额", "投资活动净现金流量"),
    "fin_net": ("筹资活动产生的现金流量净额", "筹资活动现金流量净额", "筹资活动净现金流量"),
    "net_increase": ("现金及现金等价物净增加额", "现金净增加额", "现金及现金等价物净增加(减少)额",
                     "现金净增加(减少)额"),
    "cash_begin": ("期初现金及现金等价物余额", "期初现金余额", "期初现金及现金等价物"),
    "cash_end": ("期末现金及现金等价物余额", "期末现金余额", "期末现金及现金等价物"),
    "fx": ("汇率变动对现金及现金等价物的影响",),
    "cash_other_in": ("收到其他与经营活动有关的现金",),
    "tax_refund": ("收到的税费返还",),
    "purchases": ("购买商品、接受劳务支付的现金", "购买商品接受劳务支付的现金"),
    "payroll_paid": ("支付给职工以及为职工支付的现金", "支付给职工以及为职工支付的现金净额"),
    "tax_paid": ("支付的各项税费",),
    "op_other_out": ("支付其他与经营活动有关的现金",),
    "inv_in": ("收回投资收到的现金", "取得投资收益收到的现金", "处置固定资产、无形资产和其他长期资产收回的现金净额"),
    "capex": ("购建固定资产、无形资产和其他长期资产支付的现金", "购建固定资产支付的现金",
              "购建固定资产无形资产和其他长期资产支付的现金"),
    "inv_out": ("投资活动现金流出小计",),
    "borrow_in": ("取得借款收到的现金",),
    "repay": ("偿还债务支付的现金",),
    "interest_paid": ("分配股利、利润或偿付利息支付的现金",),
    "fin_in": ("吸收投资收到的现金",),
    "fin_out": ("筹资活动现金流出小计",),
}

ALIASES = {"bs": BS, "is": IS, "cf": CF}
ALIAS_REV = {k: {} for k in ALIASES}
for _k, _d in ALIASES.items():
    for _key, _names in _d.items():
        for _n in _names:
            ALIAS_REV[_k].setdefault(clean_name(_n), _key)

LABEL = {
    "cash": "货币资金", "ar": "应收账款", "oar": "其他应收款", "prepay": "预付款项",
    "inventory": "存货", "ca_total": "流动资产合计", "fa": "固定资产", "ia": "无形资产",
    "nca_total": "非流动资产合计", "assets_total": "资产总计", "st_loan": "短期借款",
    "ap": "应付账款", "payroll": "应付职工薪酬", "oap": "其他应付款", "cl_total": "流动负债合计",
    "lt_loan": "长期借款", "ncl_total": "非流动负债合计", "liab_total": "负债合计",
    "capital": "实收资本", "surplus": "盈余公积", "retained": "未分配利润",
    "equity_total": "所有者权益合计", "le_total": "负债和所有者权益总计",
    "revenue": "营业收入", "cost": "营业成本", "tax_sur": "税金及附加", "sell_exp": "销售费用",
    "admin_exp": "管理费用", "rd_exp": "研发费用", "fin_exp": "财务费用", "op_profit": "营业利润",
    "nonop_income": "营业外收入", "nonop_exp": "营业外支出", "total_profit": "利润总额",
    "income_tax": "所得税费用", "net_profit": "净利润", "cash_sales": "销售商品、提供劳务收到的现金",
    "op_net": "经营活动产生的现金流量净额", "inv_net": "投资活动产生的现金流量净额",
    "fin_net": "筹资活动产生的现金流量净额", "net_increase": "现金及现金等价物净增加额",
    "cash_begin": "期初现金及现金等价物余额", "cash_end": "期末现金及现金等价物余额",
}

TOTALS = {"ca_total", "nca_total", "assets_total", "cl_total", "ncl_total", "liab_total",
          "equity_total", "le_total"}

SECTION_CANON = {}
for _names, _code in ((("流动资产",), "CA"), (("非流动资产",), "NCA"), (("资产",), "ASSET"),
                      (("流动负债",), "CL"), (("非流动负债",), "NCL"), (("负债",), "LIAB"),
                      (("所有者权益", "股东权益", "所有者权益或股东权益"), "EQ")):
    for _n in _names:
        SECTION_CANON[_n] = _code

FALLBACK = {
    "CA": ("cash", "note_ar", "ar", "oar", "prepay", "inventory", "other_ca"),
    "NCA": ("fa", "cip", "ia", "lt_equity"),
    "CL": ("st_loan", "ap", "advance", "payroll", "tax_pay", "oap"),
    "NCL": ("lt_loan", "bond"),
    "EQ": ("capital", "surplus", "retained"),
}

NEED = {
    "bs": [("assets_total", "资产总计"), ("liab_total", "负债合计"),
           ("equity_total", "所有者权益合计"), ("ca_total", "流动资产合计"),
           ("cl_total", "流动负债合计"), ("cash", "货币资金"), ("ar", "应收账款"),
           ("inventory", "存货"), ("retained", "未分配利润")],
    "is": [("revenue", "营业收入"), ("cost", "营业成本"), ("total_profit", "利润总额"),
           ("income_tax", "所得税费用"), ("net_profit", "净利润")],
    "cf": [("op_net", "经营活动产生的现金流量净额"),
           ("net_increase", "现金及现金等价物净增加额"),
           ("cash_begin", "期初现金及现金等价物余额"),
           ("cash_end", "期末现金及现金等价物余额")],
}

NAME_FIX = {
    "bs": "表里把这一行写成「资产总计」「负债合计」「所有者权益合计」「流动资产合计」"
          "「流动负债合计」「货币资金」「应收账款」「存货」「未分配利润」",
    "is": "表里把这一行写成「营业收入」「营业成本」「利润总额」「所得税费用」「净利润」",
    "cf": "表里把这一行写成「经营活动产生的现金流量净额」「现金及现金等价物净增加额」"
          "「期初现金及现金等价物余额」「期末现金及现金等价物余额」",
}

PAT = {"bs": ("资产负债表", "资产负债"), "is": ("利润表", "损益表", "利润"),
       "cf": ("现金流量表", "现金流")}

KIND_NAME = {"bs": "资产负债表", "is": "利润表", "cf": "现金流量表"}

UNIT_NAME = {1e8: "亿元", 1e4: "万元", 1e3: "千元", 1.0: "元"}


def unit_name(x):
    return UNIT_NAME.get(x, f"{x:g}" if x else "元")


def conv_any(sheets):
    """有没有哪张表、哪一列是按千元/万元/亿元填的（需要换算成元）。"""
    return any((sh.get("unit") or 1.0) != 1.0 or (sh.get("unit_cur") or 1.0) != 1.0
               or (sh.get("unit_prev") or 1.0) != 1.0 for sh in sheets.values())


# ---------- 读表 ----------

def cell(row, i):
    return row[i] if (i is not None and i < len(row)) else None


def find_header(rows):
    cur_names = {"本期数", "本期金额", "本期发生额", "本期", "本年累计", "本年累计数", "本期累计",
                 "期末余额", "期末数", "年末余额", "年末数", "本期期末", "期末", "金额"}
    prev_names = {"上期数", "上期金额", "上期发生额", "上期", "上年同期", "上年同期数", "上年金额",
                  "年初余额", "年初数", "期初余额", "期初数", "上期期末", "上期期末数"}
    best = (0, None, None, None, None)
    for i, r in enumerate(rows[:15]):
        names = [clean_name(c) for c in r]
        item = next((j for j, c in enumerate(names) if c in ("项目", "科目", "报表项目", "项目名称")), None)
        cur = prev = None
        for j, c in enumerate(names):
            if cur is None and c in cur_names:
                cur = j
            elif prev is None and c in prev_names:
                prev = j
        score = (3 if item is not None else 0) + (2 if cur is not None else 0) + (2 if prev is not None else 0)
        if score > best[0]:
            best = (score, i, item, cur, prev)
    if best[1] is None or best[0] < 4:
        return None, None, None, None
    return best[1], best[2], best[3], best[4]


def detect_unit(rows, hdr, cur, prev):
    base, src = None, ""
    for r in rows[: hdr + 1]:
        for c in r:
            s = str(c or "")
            if "单位" in s:
                f = unit_factor(s)
                if f:
                    base, src = f, s.strip()
    u_cur = unit_factor(str(cell(rows[hdr], cur) or "")) or base or 1.0
    u_prev = unit_factor(str(cell(rows[hdr], prev) or "")) or base or 1.0
    return (base or 1.0), src, u_cur, u_prev


def detect_period(rows, hdr, sheet_name=""):
    for r in rows[: hdr + 2]:
        for c in r:
            s = str(c or "")
            m = re.search(r"((?:19|20)\d{2})\s*年", s)
            if m:
                return int(m.group(1)), s.strip()
            m = re.search(r"((?:19|20)\d{2})[-/.]\d{1,2}", s)
            if m:
                return int(m.group(1)), s.strip()
    m = re.search(r"((?:19|20)\d{2})", sheet_name or "")
    return (int(m.group(1)), sheet_name) if m else (None, "")


def parse_sheet(ws, kind):
    rows = []
    for r in ws.iter_rows(values_only=True):
        rows.append(list(r))
        if len(rows) >= 20000:
            break
    while rows and all(c is None or str(c).strip() == "" for c in rows[-1]):
        rows.pop()
    res = {"name": ws.title, "kind": kind, "rows": rows, "items": {}, "dups": [], "unknown": [],
           "subs": [], "sections": {}, "text_cells": 0, "period": None, "period_text": "",
           "unit": 1.0, "unit_src": "", "error": ""}
    hdr, item, cur, prev = find_header(rows)
    res.update(hdr=hdr, item_col=item, cur_col=cur, prev_col=prev)
    if hdr is None:
        res["error"] = "没找到表头"
        return res
    base, src, u_cur, u_prev = detect_unit(rows, hdr, cur, prev)
    res.update(unit=base, unit_src=src, unit_cur=u_cur, unit_prev=u_prev)
    res["period"], res["period_text"] = detect_period(rows, hdr, ws.title)
    if item is None:
        res["item_col"] = item = 0

    sec = None
    for i in range(hdr + 1, len(rows)):
        r = rows[i]
        raw = cell(r, item)
        name_raw = "" if raw is None else str(raw).strip()
        if not name_raw:
            continue
        is_sub = bool(re.match(r"^\s*其中\s*[：:]", name_raw))
        name = clean_name(name_raw)
        cur_v = to_num(cell(r, cur))
        prev_v = to_num(cell(r, prev))
        if isinstance(cell(r, cur), str) and cur_v is not None:
            res["text_cells"] += 1
        if isinstance(cell(r, prev), str) and prev_v is not None:
            res["text_cells"] += 1
        if cur_v is None and prev_v is None:
            if name in SECTION_CANON:
                sec = SECTION_CANON[name]
                res["sections"].setdefault(sec, [])
            continue
        cur_v = None if cur_v is None else cur_v * u_cur
        prev_v = None if prev_v is None else prev_v * u_prev
        rec = {"name": name, "raw": name_raw, "cur": cur_v, "prev": prev_v, "row": i + 1, "key": None}
        if is_sub:
            res["subs"].append(rec)
            continue
        key = ALIAS_REV[kind].get(name)
        rec["key"] = key
        if key:
            if key in res["items"]:
                res["dups"].append((key, name, i + 1, res["items"][key]["row"]))
            else:
                res["items"][key] = rec
        else:
            res["unknown"].append(rec)
        if sec and not (name.endswith(("合计", "总计", "小计")) or key in TOTALS):
            res["sections"].setdefault(sec, []).append(rec)
    return res


def check_type(f):
    if f.suffix.lower() in (".xlsx", ".xlsm"):
        return
    if f.suffix.lower() == ".xls":
        raise hk.UserError("老的 .xls 打不开：先用 Excel 或 WPS 打开，另存为 .xlsx 再跑")
    raise hk.UserError("财务报表要 Excel（.xlsx）：三张 sheet 分别叫「资产负债表」「利润表」「现金流量表」")


def pick_sheet(names, kind, override):
    if override:
        if override not in names:
            raise hk.UserError(f"没有叫「{override}」的表；这个文件里有：{'、'.join(names)}")
        return override
    for p in PAT[kind]:
        for n in names:
            if p in n:
                return n
    return None


def load_all(f, overrides=None, need_bs=False):
    from openpyxl import load_workbook
    try:
        wb = load_workbook(str(f), data_only=True, read_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"这个 Excel 打不开（{type(e).__name__}）：确认没加密、不是 .xls 改了后缀")
    names = list(wb.sheetnames)
    out = {"file": f.name, "all": names, "sheets": {}, "missing": [], "errors": {}}
    try:
        for kind in ("bs", "is", "cf"):
            nm = pick_sheet(names, kind, (overrides or {}).get(kind))
            if not nm:
                out["missing"].append(kind)
                continue
            sh = parse_sheet(wb[nm], kind)
            if sh.get("error"):
                out["errors"][kind] = f"{nm}：{sh['error']}"
                out["missing"].append(kind)
            else:
                out["sheets"][kind] = sh
    finally:
        wb.close()
    if need_bs and "bs" not in out["sheets"]:
        raise hk.UserError("没找到能读的资产负债表：加一张 sheet 叫「资产负债表」，"
                           "第 1 行写「项目」「本期数」「上期数」，下面一行一个科目")
    return out


def overrides(a):
    return {"bs": getattr(a, "sheet_bs", None), "is": getattr(a, "sheet_is", None),
            "cf": getattr(a, "sheet_cf", None)}


# ---------- 规则 ----------

VERIFY = {
    "G01": ["把「资产总计」和「负债合计 + 所有者权益合计」各重算一遍，看差在哪一边。",
            "先查新加的科目有没有漏进合计，负数科目（累计折旧、坏账准备）有没有重复扣。",
            "两边都对不上，说明有金额串行或填错列，逐行和上一版报表比。",
            "调平以后让会计在报表上签字，别只在体检表里改数。"],
    "G02": ["把「流动资产合计 + 非流动资产合计」和「资产总计」比。",
            "差额一般就是有一项资产既没进流动、也没进非流动。",
            "看「其他非流动资产」「一年内到期的非流动资产」有没有漏归类。",
            "改合计，不要动分项。"],
    "G03": ["把「流动资产」下面每一行抄出来单独相加，不含「其中：」的明细，避免重复。",
            "和「流动资产合计」比，差额通常就是漏加或多加的那一项。",
            "看「其他流动资产」「一年内到期的非流动资产」有没有并进合计。",
            "改合计，不改分项；改完再跑一次 audit。"],
    "G04": ["把「流动负债」下面每一行抄出来相加，不含「其中：」的明细。",
            "和「流动负债合计」比，先看「一年内到期的非流动负债」「合同负债」有没有漏。",
            "负数负债（预付冲销）要按原方向加，别当成减项。",
            "改合计，不改分项。"],
    "G05": ["把「流动负债合计 + 非流动负债合计」和「负债合计」比。",
            "常见是长期借款里有一部分一年内到期，被重复算进两边。",
            "看「递延所得税负债」「预计负债」有没有漏加。",
            "改合计，不改分项。"],
    "G06": ["把「实收资本 + 盈余公积 + 未分配利润」和「所有者权益合计」比。",
            "看有没有「库存股」（减项）、「其他综合收益」漏加。",
            "有资本公积的，确认是否并进了合计。",
            "改合计，不改分项。"],
    "G07": ["把「负债和所有者权益总计」和第一行「资产总计」比。",
            "两个数应该完全一样，差一分钱都是错的。",
            "对不上时先看是不是一个用本期、一个用了上期。",
            "改到两行完全一致。"],
    "G08": ["按利润表从上到下重算营业利润：收入 − 成本 − 税金 − 销售 − 管理 − 研发 − 财务。",
            "看「其他收益」「投资收益」「公允价值变动收益」有没有漏加或重复。",
            "研发费用没有单列的，确认是不是并进了管理费用，避免扣两次。",
            "用财务系统里的科目余额表对一遍。"],
    "G09": ["用「营业利润 + 营业外收入 − 营业外支出」重算利润总额。",
            "营业外收支里的大额项目要单独看（政府补助、罚款、处置资产）。",
            "有「以前年度损益调整」的，不应放在这里。",
            "和总账的利润总额对一遍。"],
    "G10": ["用「利润总额 − 所得税费用」重算净利润。",
            "看有没有递延所得税、汇算清缴补税。",
            "所得税费用为负（退税）时按负数算。",
            "和纳税申报表、汇算清缴报告对一遍。"],
    "G11": ["拿上一年报表的「未分配利润」期末数当本期期初。",
            "加本期净利润，减去分红、提取盈余公积，和表里期末数比。",
            "表里少了，查是不是分红、转增资本没扣；表里多了，查净利润是不是记重了。",
            "本期有分红的，跑 audit 时加 --dividend 金额再算一次。"],
    "G12": ["用「期初现金余额 + 现金净增加额」重算期末现金。",
            "看净增加额是不是用了未审数，汇率变动有没有加。",
            "差额几千元多是四舍五入；差额大要拿银行流水和银行对账单核。",
            "期末现金要和资产负债表货币资金对得上（受限资金除外）。"],
    "G13": ["把经营、投资、筹资三个净额相加，和「现金及现金等价物净增加额」比。",
            "常见是借款、还款漏了一笔，或者投资支出记到了经营活动。",
            "对着借款合同、银行流水逐笔核。",
            "三段净额是编表时算出来的，一般错在分类，不在金额。"],
    "G14": ["把资产负债表「货币资金」和现金流量表「期末现金及现金等价物余额」比。",
            "差额先看受限资金：保证金、承兑保证金、冻结款不算现金等价物。",
            "再看未达账项、在途资金、外币折算差额。",
            "差额超过 1% 要拿银行对账单和函证核。"],
    "R01": ["本期毛利率 =（营业收入 − 营业成本）÷ 营业收入，和上期比。",
            "拆量价：售价变了没有？成本里料、工、费哪块涨了？",
            "看产品结构：低毛利产品占比是不是上来了。",
            "确认成本口径没变（运费、佣金有没有从费用挪进成本）。"],
    "R02": ["净利率 = 净利润 ÷ 营业收入，和上期、同行比。",
            "毛利率没怎么变但净利率掉了，查期间费用和所得税。",
            "有一次性收益或损失的，剔掉再看。",
            "净利率为负时，先看是毛利不够还是费用太高。"],
    "R03": ["资产负债率 = 负债合计 ÷ 资产总计。",
            "把有息负债（短期借款 + 长期借款 + 应付债券）单独列出来，看到期结构。",
            "超过 70% 要拿借款合同、还款计划核一年内到期的部分。",
            "有对外担保、明股实债的，要让财务补充说明。"],
    "R04": ["流动比率 = 流动资产合计 ÷ 流动负债合计。",
            "看流动资产里变现慢的部分：存货、预付、其他应收各占多少。",
            "低于 1.5 时，把一年内到期的非流动负债也加进分母再看一次。",
            "和银行授信、现金流一起看，别只看一个数。"],
    "R05": ["速动比率 =（流动资产 − 存货）÷ 流动负债。",
            "保守口径再把预付账款、其他应收款也剔掉。",
            "贸易、制造这类存货重的行业，速动比率比流动比率更有参考价值。",
            "低于 1 时，看最近三个月的回款和授信额度。"],
    "R06": ["应收账款周转天数 = 应收账款 ÷ 营业收入 × 360。",
            "拿应收明细账看账龄：1 年以上的占多少，坏账准备提了多少。",
            "看前五大欠款客户，有没有关联方、有没有逾期。",
            "和收入增速比：应收涨得比收入快，说明在放宽信用。"],
    "R07": ["存货周转天数 = 存货 ÷ 营业成本 × 360。",
            "拿存货明细看结构：原材料、在产品、库存商品各占多少。",
            "看长库龄、呆滞品，跌价准备提了没有。",
            "和同行比，明显偏慢的要去仓库盘一次。"],
    "R08": ["经营现金流净额 ÷ 净利润。",
            "低于 60% 说明利润没变成现金：看应收、存货是不是在涨。",
            "把「销售商品收到的现金」和营业收入比，看钱收回来没有。",
            "连续两年低于 50%，要查收入确认政策和关联交易。"],
    "R09": ["销售收现比 = 销售商品、提供劳务收到的现金 ÷ 营业收入。",
            "低于 90% 说明有赊销或回款慢。",
            "收现含增值税、收入不含税，合理值一般略高于 100%。",
            "和应收周转天数一起看，两个都差就是回款出了问题。"],
    "S01": ["其他应收款 ÷ 资产总计。",
            "拿其他应收款明细看：备用金、押金、关联方往来、股东借款各多少。",
            "关联方占大头、长期挂账不动的，重点核。",
            "有股东借款的，看有没有利息、有没有超过一个纳税年度。"],
    "S02": ["看经营现金流净额和净利润的正负。",
            "经营净额为负、净利为正，先看应收和存货占款。",
            "连续两年这样，查收入确认、关联交易和在建工程。",
            "把「购买商品支付的现金」和营业成本比，看是不是在囤货。"],
    "S03": ["应收账款增速 =（本期 − 上期）÷ 上期；营业收入增速同样算。",
            "应收涨得比收入快，看是不是放宽了账期、年底突击发货。",
            "拿前十大客户的销售和回款对一遍。",
            "看期末后一个月的回款，有没有大量退货。"],
    "S04": ["存货增速和营业成本增速比。",
            "存货涨得比成本快，看是不是备货过多、产品滞销。",
            "结合存货周转天数和跌价准备一起看。",
            "把库存商品按库龄排一下，看长库龄的占比。"],
    "S05": ["货币资金 ÷ 总资产；有息负债（短期借款 + 长期借款 + 应付债券）÷ 总资产。",
            "账上钱多又借得多，问一句：钱是不是受限？借款利率多少？",
            "拿银行函证、借款合同、利息支出核。",
            "看利息收入能不能覆盖利息支出，存贷双高往往伴随资金占用。"],
    "S06": ["拿同行上市公司或行业均值做参照，跑 audit 时加 --peer-gm 35。",
            "毛利率明显高于同行，看是不是有独特优势（品牌、技术、渠道）。",
            "解释不了的高毛利，查收入真实性和成本完整性。",
            "和同规模、同区域的公司比更准。"],
    "S07": ["应收账款 ÷ 营业收入。",
            "超过 30% 相当于一个季度的收入没收回来。",
            "结合账龄和坏账准备看。",
            "年底突击确认收入的，这个比例会突然跳高。"],
}

REASONS = {
    "G01": ["有一项资产或负债漏进合计", "金额串行、填错列", "报表模板改过，合计公式没跟着改"],
    "G02": ["资产分类不对", "有其他流动资产/其他非流动资产没归类", "合计公式漏项"],
    "G03": ["新加科目没并进合计", "「其中：」明细被重复加了一次", "其他流动资产漏加"],
    "G04": ["一年内到期的非流动负债没并进来", "合同负债、预收款项漏加", "负数负债方向算反"],
    "G05": ["一年内到期的长期借款两边都算了", "递延所得税负债、预计负债漏加", "合计公式漏项"],
    "G06": ["库存股没作为减项", "其他综合收益、资本公积漏加", "合计公式没更新"],
    "G07": ["一行用本期、一行用上期", "手工填数没联动", "模板公式引用错行"],
    "G08": ["其他收益、投资收益漏加", "研发费用扣了两次", "成本费用口径不一致"],
    "G09": ["营业外收支漏项", "政府补助记错位置", "以前年度损益调整混进来"],
    "G10": ["所得税费用含递延所得税", "汇算清缴补税没入账", "利润总额抄错"],
    "G11": ["分红、提取盈余公积没扣", "净利润记重或记漏", "上年期末数结转错"],
    "G12": ["汇率变动没加", "净增加额用了未审数", "期末数手工改过"],
    "G13": ["借款、还款漏记", "投资支出记到经营活动", "三段净额有一段落错"],
    "G14": ["受限资金（保证金、冻结款）", "未达账项、在途资金", "外币折算差额"],
    "R01": ["原材料涨价、售价没跟上", "折扣、返利拉低成交价", "低毛利产品占比上升", "成本口径变了"],
    "R02": ["费用增长快于收入", "一次性损失", "所得税率变化", "投资收益波动"],
    "R03": ["借款增加", "亏损侵蚀权益", "应付款集中到期"],
    "R04": ["短期借款增加", "应付款集中", "存货、应收占款"],
    "R05": ["存货积压", "短期借款增加", "预付、其他应收占款"],
    "R06": ["放宽信用政策", "大客户回款慢", "年底突击发货", "关联方占款"],
    "R07": ["备货过多", "产品滞销", "成本下降但存货没降", "跌价准备没提"],
    "R08": ["应收、存货占款", "收入确认早于收款", "关联交易未回款"],
    "R09": ["赊销比例上升", "回款变慢", "预收款减少", "票据结算增加"],
    "S01": ["关联方往来", "股东借款", "押金、备用金长期挂账", "代垫费用"],
    "S02": ["应收和存货占款", "收入确认激进", "关联交易", "在建工程占用"],
    "S03": ["放宽账期", "年底突击发货", "关联方销售", "收入确认提前"],
    "S04": ["备货过多", "产品滞销", "成本下降", "存货跌价没提"],
    "S05": ["资金被占用或受限", "一边存款一边高息借款", "大股东占款", "存贷业务考核"],
    "S06": ["产品结构不同", "成本口径不同", "收入真实性存疑", "有独特资源优势"],
    "S07": ["赊销比例高", "大客户集中", "年底突击确认收入"],
}


def mk(rid, cat, name, cur, prev, th, level, note, impact=0.0, fmt=None, chg=None):
    return {"id": rid, "cat": cat, "name": name, "cur": cur, "prev": prev, "th": th,
            "level": level, "note": note, "impact": impact, "fmt": fmt, "chg": chg}


def evaluate(ctx):
    S = ctx["sheets"]
    R = []

    def g(kind, key, p="cur"):
        sh = S.get(kind)
        if not sh or sh.get("error"):
            return None
        it = sh["items"].get(key)
        return None if it is None else it.get(p)

    def sec_vals(sec, p):
        sh = S.get("bs")
        if not sh or sh.get("error"):
            return None, ["资产负债表"]
        items = list(sh["sections"].get(sec) or [])
        if not items:
            for k in FALLBACK.get(sec, ()):
                it = sh["items"].get(k)
                if it:
                    items.append(it)
        if not items:
            return None, []
        miss = [it["name"] for it in items if it.get(p) is None]
        if miss:
            return None, miss
        return sum(it[p] for it in items), []

    def parts_text(keys, p):
        return " + ".join(f"{LABEL[k]} {money(g('bs', k, p))}" for k in keys)



    def bal(rid, name, total_key, part_keys=None, sec=None):
        st = {}
        for p in ("cur", "prev"):
            t = g("bs", total_key, p)
            if sec:
                s, miss = sec_vals(sec, p)
                label = "各分项"
            else:
                vals = [g("bs", k, p) for k in (part_keys or [])]
                miss = [LABEL[k] for k, x in zip(part_keys or [], vals) if x is None]
                s = None if miss else sum(vals)
                label = "各分项" if len(part_keys or []) > 2 else ""
            st[p] = {"t": t, "s": s, "miss": miss,
                     "d": (t - s) if (t is not None and s is not None) else None}
        if all(st[p]["d"] is None for p in ("cur", "prev")):
            miss = []
            if st["cur"]["t"] is None:
                miss.append(LABEL.get(total_key, total_key))
            if st["cur"]["s"] is None:
                miss += (st["cur"]["miss"] or ["分项"]) if sec else \
                    [LABEL[k] for k in (part_keys or []) if g("bs", k, "cur") is None]
            R.append(mk(rid, "勾稽", name, None, None, "差额 = 0（容差 1 元）", "无法判断",
                        "缺：" + "、".join(dict.fromkeys(miss)) + "，没算。"))
            return
        bad = any(st[p]["d"] is not None and abs(st[p]["d"]) > TOL for p in ("cur", "prev"))
        level = "异常" if bad else "正常"
        c = st["cur"]
        if sec:
            detail = f"{LABEL.get(total_key, total_key)} {money(c['t'])}；分项合计 {money(c['s'])}"
        else:
            detail = f"{LABEL.get(total_key, total_key)} {money(c['t'])}；{parts_text(part_keys or [], 'cur')}"
        note = f"{detail}；差额 {sgn(c['d'])} 元。"
        if st["prev"]["d"] is not None:
            note += f"上期差额 {sgn(st['prev']['d'])} 元。"
        if level == "异常":
            note += "两边应完全相等，差一分钱都说明表里有错。"
        R.append(mk(rid, "勾稽", name, c["d"], st["prev"]["d"], "差额 = 0（容差 1 元）", level,
                    note, abs(c["d"] or 0), "+#,##0;-#,##0;0"))

    bal("G01", "资产总计 = 负债合计 + 所有者权益合计", "assets_total",
        part_keys=("liab_total", "equity_total"))
    bal("G02", "资产总计 = 流动资产合计 + 非流动资产合计", "assets_total",
        part_keys=("ca_total", "nca_total"))
    bal("G03", "流动资产合计 = 流动资产各分项之和", "ca_total", sec="CA")
    bal("G04", "流动负债合计 = 流动负债各分项之和", "cl_total", sec="CL")
    bal("G05", "负债合计 = 流动负债合计 + 非流动负债合计", "liab_total",
        part_keys=("cl_total", "ncl_total"))
    bal("G06", "所有者权益合计 = 权益各分项之和", "equity_total", sec="EQ")
    bal("G07", "负债和所有者权益总计 = 资产总计", "le_total", part_keys=("assets_total",))

    # G08 营业利润
    exp_keys = [("tax_sur", "税金及附加"), ("sell_exp", "销售费用"), ("admin_exp", "管理费用"),
                ("rd_exp", "研发费用"), ("fin_exp", "财务费用")]
    st = {}
    for p in ("cur", "prev"):
        rev, cost, op = g("is", "revenue", p), g("is", "cost", p), g("is", "op_profit", p)
        if rev is None or cost is None or op is None:
            st[p] = None
            continue
        calc = rev - cost
        miss = []
        for k, lab in exp_keys:
            x = g("is", k, p)
            if x is None:
                miss.append(lab)
            else:
                calc -= x
        st[p] = {"d": op - calc, "calc": calc, "op": op, "miss": miss}
    if st["cur"] is None and st["prev"] is None:
        R.append(mk("G08", "勾稽", "营业利润 = 营业收入 − 成本 − 税金 − 销售 − 管理 − 研发 − 财务",
                    None, None, "差额 = 0（容差 1 元）", "无法判断",
                    "缺营业收入、营业成本或营业利润，没算。"))
    else:
        bad = any(st[p] and abs(st[p]["d"]) > TOL for p in ("cur", "prev"))
        c = st["cur"] or st["prev"]
        note = f"按公式算 {money(c['calc'])}，表里营业利润 {money(c['op'])}，差额 {sgn(c['d'])} 元。"
        miss = c["miss"]
        if miss:
            note += "表里没有" + "、".join(miss) + "，按 0 算；如果有，差额可能就是它们。"
        note += "公式没含其他收益、投资收益；表里有这两项的，先扣掉再比。"
        R.append(mk("G08", "勾稽", "营业利润 = 营业收入 − 成本 − 税金 − 销售 − 管理 − 研发 − 财务",
                    c["d"], (st["prev"] or {}).get("d") if st["prev"] else None,
                    "差额 = 0（容差 1 元）", "异常" if bad else "正常", note,
                    abs(c["d"]), "+#,##0;-#,##0;0"))

    st = {}
    for p in ("cur", "prev"):
        t, op = g("is", "total_profit", p), g("is", "op_profit", p)
        ni, ne = g("is", "nonop_income", p), g("is", "nonop_exp", p)
        if t is None or op is None:
            st[p] = None
        else:
            st[p] = t - (op + (ni or 0.0) - (ne or 0.0))
    if st["cur"] is None and st["prev"] is None:
        R.append(mk("G09", "勾稽", "利润总额 = 营业利润 + 营业外收入 − 营业外支出", None, None,
                    "差额 = 0（容差 1 元）", "无法判断", "缺利润总额或营业利润，没算。"))
    else:
        bad = any(st[p] is not None and abs(st[p]) > TOL for p in ("cur", "prev"))
        c = st["cur"] if st["cur"] is not None else st["prev"]
        note = (f"营业利润 {money(g('is','op_profit','cur'))} + 营业外收入 "
                f"{money(g('is','nonop_income','cur'))} − 营业外支出 {money(g('is','nonop_exp','cur'))}"
                f"；表里利润总额 {money(g('is','total_profit','cur'))}；差额 {sgn(c)} 元。")
        R.append(mk("G09", "勾稽", "利润总额 = 营业利润 + 营业外收入 − 营业外支出", c, st["prev"],
                    "差额 = 0（容差 1 元）", "异常" if bad else "正常", note, abs(c),
                    "+#,##0;-#,##0;0"))

    st = {}
    for p in ("cur", "prev"):
        t, a, n = g("is", "total_profit", p), g("is", "income_tax", p), g("is", "net_profit", p)
        st[p] = None if (t is None or a is None or n is None) else n - (t - a)
    if st["cur"] is None and st["prev"] is None:
        R.append(mk("G10", "勾稽", "净利润 = 利润总额 − 所得税费用", None, None,
                    "差额 = 0（容差 1 元）", "无法判断", "缺利润总额、所得税费用或净利润，没算。"))
    else:
        bad = any(st[p] is not None and abs(st[p]) > TOL for p in ("cur", "prev"))
        c = st["cur"] if st["cur"] is not None else st["prev"]
        note = (f"利润总额 {money(g('is','total_profit','cur'))} − 所得税费用 "
                f"{money(g('is','income_tax','cur'))} = "
                f"{money((g('is','total_profit','cur') or 0) - (g('is','income_tax','cur') or 0))}；"
                f"表里净利润 {money(g('is','net_profit','cur'))}；差额 {sgn(c)} 元。")
        R.append(mk("G10", "勾稽", "净利润 = 利润总额 − 所得税费用", c, st["prev"],
                    "差额 = 0（容差 1 元）", "异常" if bad else "正常", note, abs(c),
                    "+#,##0;-#,##0;0"))

    # G11 未分配利润
    ret_c, ret_p = g("bs", "retained"), g("bs", "retained", "prev")
    np_c = g("is", "net_profit")
    div = ctx.get("dividend", 0.0)
    if ret_c is None or ret_p is None or np_c is None:
        R.append(mk("G11", "勾稽", "期末未分配利润 = 期初 + 净利润 − 分红", None, None,
                    "差额 = 0（容差 1 元）", "无法判断",
                    "缺：上期未分配利润、本期未分配利润或本期净利润，没算。"))
    else:
        expect = ret_p + np_c - div
        d = ret_c - expect
        note = (f"期初（上期期末）{money(ret_p)} + 净利润 {money(np_c)} − 分红 {money(div)} = "
                f"{money(expect)}；表里 {money(ret_c)}；差额 {sgn(d)} 元。")
        if div == 0:
            note += "没填分红（--dividend 默认 0），本期有分红或提取盈余公积的，先填上再判断。"
        R.append(mk("G11", "勾稽", "期末未分配利润 = 期初 + 净利润 − 分红", d, None,
                    "差额 = 0（容差 1 元）", "异常" if abs(d) > TOL else "正常", note, abs(d),
                    "+#,##0;-#,##0;0"))

    # G12 期末现金
    beg, inc, end = g("cf", "cash_begin"), g("cf", "net_increase"), g("cf", "cash_end")
    if beg is None or inc is None or end is None:
        R.append(mk("G12", "勾稽", "期末现金 = 期初现金 + 现金净增加额", None, None,
                    "差额 = 0（容差 1 元）", "无法判断",
                    "缺期初现金、净增加额或期末现金，没算。"))
    else:
        d = end - (beg + inc)
        note = f"期初 {money(beg)} + 净增加额 {money(inc)} = {money(beg + inc)}；期末 {money(end)}；差额 {sgn(d)} 元。"
        R.append(mk("G12", "勾稽", "期末现金 = 期初现金 + 现金净增加额", d, None,
                    "差额 = 0（容差 1 元）", "异常" if abs(d) > TOL else "正常", note, abs(d),
                    "+#,##0;-#,##0;0"))

    # G13 三段净额
    o, i, f_ = g("cf", "op_net"), g("cf", "inv_net"), g("cf", "fin_net")
    if o is None or i is None or f_ is None or inc is None:
        R.append(mk("G13", "勾稽", "经营 + 投资 + 筹资净额 = 现金净增加额", None, None,
                    "差额 = 0（容差 1 元）", "无法判断", "缺经营、投资、筹资净额或净增加额，没算。"))
    else:
        d = inc - (o + i + f_)
        note = (f"经营 {money(o)} + 投资 {money(i)} + 筹资 {money(f_)} = {money(o + i + f_)}；"
                f"净增加额 {money(inc)}；差额 {sgn(d)} 元。")
        R.append(mk("G13", "勾稽", "经营 + 投资 + 筹资净额 = 现金净增加额", d, None,
                    "差额 = 0（容差 1 元）", "异常" if abs(d) > TOL else "正常", note, abs(d),
                    "+#,##0;-#,##0;0"))

    # G14 货币资金 vs 期末现金
    cash = g("bs", "cash")
    if cash is None or end is None:
        R.append(mk("G14", "勾稽", "货币资金 = 期末现金及现金等价物", None, None,
                    "差额 ≤ 货币资金 1%（受限资金另说）", "无法判断",
                    "缺货币资金或期末现金，没算。"))
    else:
        d = cash - end
        r = abs(d) / cash if cash else 1.0
        level = "正常" if abs(d) <= TOL else ("关注" if r <= 0.01 else "异常")
        note = f"货币资金 {money(cash)}；期末现金 {money(end)}；差 {sgn(d)} 元（占 {pct(r,2)}）。"
        if abs(d) > TOL:
            note += "差额可能是受限资金（保证金、冻结款）或未达账项，拿银行对账单核。"
        R.append(mk("G14", "勾稽", "货币资金 = 期末现金及现金等价物", d, None,
                    "差额 ≤ 货币资金 1%", level, note, abs(d), "+#,##0;-#,##0;0"))

    # ---- 比率 ----
    rev_c, rev_p = g("is", "revenue"), g("is", "revenue", "prev")
    cost_c, cost_p = g("is", "cost"), g("is", "cost", "prev")
    np_c, np_p = g("is", "net_profit"), g("is", "net_profit", "prev")
    a_c, a_p = g("bs", "assets_total"), g("bs", "assets_total", "prev")
    l_c, l_p = g("bs", "liab_total"), g("bs", "liab_total", "prev")
    ca_c, ca_p = g("bs", "ca_total"), g("bs", "ca_total", "prev")
    cl_c, cl_p = g("bs", "cl_total"), g("bs", "cl_total", "prev")
    inv_c, inv_p = g("bs", "inventory"), g("bs", "inventory", "prev")
    ar_c, ar_p = g("bs", "ar"), g("bs", "ar", "prev")

    def divide(a, b):
        return None if (a is None or b in (None, 0)) else a / b

    gm_c = divide(None if (rev_c is None or cost_c is None) else rev_c - cost_c, rev_c)
    gm_p = divide(None if (rev_p is None or cost_p is None) else rev_p - cost_p, rev_p)
    if gm_c is None:
        R.append(mk("R01", "比率", "毛利率", None, None, "同比变动 ≤ 5 个百分点", "无法判断",
                    "缺营业收入或营业成本，没算毛利率。"))
    else:
        dd = None if gm_p is None else gm_c - gm_p
        level = "异常" if (gm_c < 0 or (dd is not None and abs(dd) > 0.10)) else \
            ("关注" if (dd is not None and abs(dd) > 0.05) else "正常")
        note = (f"（{money(rev_c)} − {money(cost_c)}）÷ {money(rev_c)} = {pct(gm_c)}；"
                f"上期 {pct(gm_p)}，变动 {pp(dd)}。")
        R.append(mk("R01", "比率", "毛利率", gm_c, gm_p, "同比变动 ≤ 5 个百分点", level, note,
                    abs(dd or 0), "0.0%", dd))

    nm_c = divide(np_c, rev_c)
    nm_p = divide(np_p, rev_p)
    if nm_c is None:
        R.append(mk("R02", "比率", "净利率", None, None, "同比变动 ≤ 3 个百分点", "无法判断",
                    "缺营业收入或净利润，没算净利率。"))
    else:
        dd = None if nm_p is None else nm_c - nm_p
        level = "异常" if (nm_c < 0 or (dd is not None and abs(dd) > 0.06)) else \
            ("关注" if (dd is not None and abs(dd) > 0.03) else "正常")
        note = f"净利润 {money(np_c)} ÷ 营业收入 {money(rev_c)} = {pct(nm_c)}；上期 {pct(nm_p)}，变动 {pp(dd)}。"
        R.append(mk("R02", "比率", "净利率", nm_c, nm_p, "同比变动 ≤ 3 个百分点", level, note,
                    abs(dd or 0), "0.0%", dd))

    dr_c = divide(l_c, a_c)
    dr_p = divide(l_p, a_p)
    if dr_c is None:
        R.append(mk("R03", "比率", "资产负债率", None, None, "≤ 70%；同比变动 ≤ 10 个百分点",
                    "无法判断", "缺负债合计或资产总计，没算。"))
    else:
        dd = None if dr_p is None else dr_c - dr_p
        level = "异常" if dr_c > 0.85 else ("关注" if (dr_c > 0.70 or (dd is not None and abs(dd) > 0.10)) else "正常")
        note = f"负债合计 {money(l_c)} ÷ 资产总计 {money(a_c)} = {pct(dr_c)}；上期 {pct(dr_p)}，变动 {pp(dd)}。"
        R.append(mk("R03", "比率", "资产负债率", dr_c, dr_p, "≤ 70%；同比变动 ≤ 10 个百分点",
                    level, note, abs(dd or 0), "0.0%", dd))

    cr_c = divide(ca_c, cl_c)
    cr_p = divide(ca_p, cl_p)
    if cr_c is None:
        R.append(mk("R04", "比率", "流动比率", None, None, "≥ 1.5；同比变动 ≤ 0.5", "无法判断",
                    "缺流动资产合计或流动负债合计，没算。"))
    else:
        dd = None if cr_p is None else cr_c - cr_p
        level = "异常" if cr_c < 1 else ("关注" if (cr_c < 1.5 or (dd is not None and abs(dd) > 0.5)) else "正常")
        note = (f"流动资产 {money(ca_c)} ÷ 流动负债 {money(cl_c)} = {cr_c:.2f}；"
                f"上期 {'—' if cr_p is None else f'{cr_p:.2f}'}，"
                f"变动 {'—' if dd is None else f'{dd:+.2f}'}。")
        R.append(mk("R04", "比率", "流动比率", cr_c, cr_p, "≥ 1.5；同比变动 ≤ 0.5", level, note,
                    abs(dd or 0), "0.00", dd))

    qr_c = None if (ca_c is None or inv_c is None or cl_c in (None, 0)) else (ca_c - inv_c) / cl_c
    qr_p = None if (ca_p is None or inv_p is None or cl_p in (None, 0)) else (ca_p - inv_p) / cl_p
    if qr_c is None:
        R.append(mk("R05", "比率", "速动比率", None, None, "≥ 1；同比变动 ≤ 0.5", "无法判断",
                    "缺流动资产、存货或流动负债，没算。"))
    else:
        dd = None if qr_p is None else qr_c - qr_p
        level = "异常" if qr_c < 0.7 else ("关注" if (qr_c < 1 or (dd is not None and abs(dd) > 0.5)) else "正常")
        note = (f"（流动资产 {money(ca_c)} − 存货 {money(inv_c)}）÷ 流动负债 {money(cl_c)} = {qr_c:.2f}；"
                f"上期 {'—' if qr_p is None else f'{qr_p:.2f}'}，"
                f"变动 {'—' if dd is None else f'{dd:+.2f}'}。")
        R.append(mk("R05", "比率", "速动比率", qr_c, qr_p, "≥ 1；同比变动 ≤ 0.5", level, note,
                    abs(dd or 0), "0.00", dd))

    def turn(x, y, base):
        return None if (x is None or y in (None, 0)) else x / y * base

    ad_c, ad_p = turn(ar_c, rev_c, 360), turn(ar_p, rev_p, 360)
    if ad_c is None:
        R.append(mk("R06", "比率", "应收账款周转天数", None, None, "≤ 90 天；同比增加 ≤ 15 天",
                    "无法判断", "缺应收账款或营业收入，没算。"))
    else:
        dd = None if ad_p is None else ad_c - ad_p
        level = "异常" if (ad_c > 180 or (dd is not None and dd > 30)) else \
            ("关注" if (ad_c > 90 or (dd is not None and dd > 15)) else "正常")
        note = f"应收账款 {money(ar_c)} ÷ 营业收入 {money(rev_c)} × 360 = {days(ad_c)}；" \
               f"上期 {days(ad_p)}，变动 {sgn(dd)} 天（按期末余额算，没用平均余额）。"
        R.append(mk("R06", "比率", "应收账款周转天数", ad_c, ad_p, "≤ 90 天；同比增加 ≤ 15 天",
                    level, note, abs(dd or 0), "0.0", dd))

    id_c, id_p = turn(inv_c, cost_c, 360), turn(inv_p, cost_p, 360)
    if id_c is None:
        R.append(mk("R07", "比率", "存货周转天数", None, None, "≤ 120 天；同比增加 ≤ 20 天",
                    "无法判断", "缺存货或营业成本，没算。"))
    else:
        dd = None if id_p is None else id_c - id_p
        level = "异常" if (id_c > 180 or (dd is not None and dd > 40)) else \
            ("关注" if (id_c > 120 or (dd is not None and dd > 20)) else "正常")
        note = f"存货 {money(inv_c)} ÷ 营业成本 {money(cost_c)} × 360 = {days(id_c)}；" \
               f"上期 {days(id_p)}，变动 {sgn(dd)} 天。"
        R.append(mk("R07", "比率", "存货周转天数", id_c, id_p, "≤ 120 天；同比增加 ≤ 20 天",
                    level, note, abs(dd or 0), "0.0", dd))

    ocf = g("cf", "op_net")
    r8_c = divide(ocf, np_c)
    r8_p = divide(g("cf", "op_net", "prev"), np_p)
    if ocf is None or np_c is None or np_c <= 0:
        R.append(mk("R08", "比率", "经营现金流 / 净利润", r8_c, r8_p, "≥ 60%", "无法判断",
                    "净利润不为正或缺经营现金流，这个指标没有意义，没判断。"))
    else:
        level = "异常" if r8_c < 0 else ("关注" if r8_c < 0.60 else "正常")
        note = f"经营现金流净额 {money(ocf)} ÷ 净利润 {money(np_c)} = {pct(r8_c)}；上期 {pct(r8_p)}。"
        R.append(mk("R08", "比率", "经营现金流 / 净利润", r8_c, r8_p, "≥ 60%", level, note,
                    0.60 - r8_c if r8_c < 0.60 else 0, "0.0%", (r8_c - r8_p) if r8_p is not None else None))

    cs = g("cf", "cash_sales")
    r9_c = divide(cs, rev_c)
    r9_p = divide(g("cf", "cash_sales", "prev"), rev_p)
    if r9_c is None:
        R.append(mk("R09", "比率", "销售收现比", None, None, "≥ 90%", "无法判断",
                    "缺销售商品收到的现金或营业收入，没算。"))
    else:
        level = "异常" if r9_c < 0.80 else ("关注" if r9_c < 0.90 else "正常")
        note = f"销售商品收到的现金 {money(cs)} ÷ 营业收入 {money(rev_c)} = {pct(r9_c)}；上期 {pct(r9_p)}。" \
               "收现含增值税、收入不含税，合理值一般略高于 100%。"
        R.append(mk("R09", "比率", "销售收现比", r9_c, r9_p, "≥ 90%", level, note,
                    0.90 - r9_c if r9_c < 0.90 else 0, "0.0%",
                    (r9_c - r9_p) if r9_p is not None else None))

    # ---- 信号 ----
    oar_c = g("bs", "oar")
    s1 = divide(oar_c, a_c)
    if s1 is None:
        R.append(mk("S01", "信号", "其他应收款占资产比", None, None, "≤ 5%", "无法判断",
                    "缺其他应收款或资产总计，没算。"))
    else:
        level = "异常" if s1 > 0.10 else ("关注" if s1 > 0.05 else "正常")
        note = f"其他应收款 {money(oar_c)} ÷ 资产总计 {money(a_c)} = {pct(s1, 2)}。"
        R.append(mk("S01", "信号", "其他应收款占资产比", s1, None, "≤ 5%；> 10% 异常",
                    level, note, s1, "0.00%"))

    s2_c = g("cf", "op_net")
    s2_p = g("cf", "op_net", "prev")
    if s2_c is None or np_c is None:
        R.append(mk("S02", "信号", "经营现金流连续为负而净利润为正", None, None,
                    "两期经营净额都不为负", "无法判断", "缺经营现金流或净利润，没算。"))
    else:
        neg_both = (s2_c < 0 and s2_p is not None and s2_p < 0)
        pos_np = (np_c > 0) or (np_p is not None and np_p > 0)
        one = (s2_c < 0 and np_c > 0) or (s2_p is not None and s2_p < 0 and np_p is not None and np_p > 0)
        level = "异常" if (neg_both and pos_np) else ("关注" if one else "正常")
        note = f"经营净额 本期 {money(s2_c)}、上期 {money(s2_p)}；净利润 本期 {money(np_c)}、上期 {money(np_p)}。"
        if level != "正常":
            note += "利润是正的、现金是负的，先查应收和存货占款。"
        R.append(mk("S02", "信号", "经营现金流连续为负而净利润为正", s2_c, s2_p,
                    "两期经营净额都不为负", level, note, abs(s2_c) if s2_c < 0 else 0, "#,##0"))

    g_ar = None if (ar_c is None or not ar_p) else ar_c / ar_p - 1
    g_rev = None if (rev_c is None or not rev_p) else rev_c / rev_p - 1
    if g_ar is None or g_rev is None:
        R.append(mk("S03", "信号", "应收账款增速 − 收入增速", None, None, "≤ 8 个百分点",
                    "无法判断", "缺两期应收账款或营业收入，没算。"))
    else:
        gap = g_ar - g_rev
        level = "异常" if gap > 0.20 else ("关注" if gap > 0.08 else "正常")
        note = f"应收账款增速 {pct(g_ar)}，收入增速 {pct(g_rev)}，差 {pp(gap)}。"
        R.append(mk("S03", "信号", "应收账款增速 − 收入增速", gap, None, "≤ 8 个百分点；> 20 异常",
                    level, note, abs(gap), "+0.0%;-0.0%"))

    g_inv = None if (inv_c is None or not inv_p) else inv_c / inv_p - 1
    g_cost = None if (cost_c is None or not cost_p) else cost_c / cost_p - 1
    if g_inv is None or g_cost is None:
        R.append(mk("S04", "信号", "存货增速 − 营业成本增速", None, None, "≤ 8 个百分点",
                    "无法判断", "缺两期存货或营业成本，没算。"))
    else:
        gap = g_inv - g_cost
        level = "异常" if gap > 0.20 else ("关注" if gap > 0.08 else "正常")
        note = f"存货增速 {pct(g_inv)}，营业成本增速 {pct(g_cost)}，差 {pp(gap)}。"
        R.append(mk("S04", "信号", "存货增速 − 营业成本增速", gap, None, "≤ 8 个百分点；> 20 异常",
                    level, note, abs(gap), "+0.0%;-0.0%"))

    st_loan, lt_loan, bond = g("bs", "st_loan"), g("bs", "lt_loan"), g("bs", "bond")
    if cash is None or a_c is None or (st_loan is None and lt_loan is None):
        R.append(mk("S05", "信号", "存贷双高", None, None, "货币资金 ≥ 20% 且有息负债 ≥ 10%",
                    "无法判断", "缺货币资金、资产总计或借款科目，没算。"))
    else:
        debt = (st_loan or 0) + (lt_loan or 0) + (bond or 0)
        c_share, d_share = cash / a_c, debt / a_c
        level = "异常" if (c_share >= 0.30 and d_share >= 0.20) else \
            ("关注" if (c_share >= 0.20 and d_share >= 0.10) else "正常")
        note = f"货币资金占总资产 {pct(c_share, 2)}，有息负债（短期+长期借款）{money(debt)}，占 {pct(d_share, 2)}。"
        R.append(mk("S05", "信号", "存贷双高", c_share, None,
                    "货币资金 ≥ 20% 且有息负债 ≥ 10%", level, note, d_share, "0.00%"))

    peer = ctx.get("peer_gm")
    if gm_c is None:
        R.append(mk("S06", "信号", "毛利率显著高于同行", None, None, "≤ 同行 + 8 个百分点",
                    "无法判断", "缺营业收入或营业成本，没算毛利率。"))
    elif peer is None:
        R.append(mk("S06", "信号", "毛利率显著高于同行", gm_c, None, "≤ 同行 + 8 个百分点",
                    "无法判断", "没填同行毛利率（跑 audit 时加 --peer-gm 35），这一步没做。",
                    0, "0.0%"))
    else:
        gap = gm_c - peer
        level = "异常" if gap > 0.15 else ("关注" if gap > 0.08 else "正常")
        note = f"本公司毛利率 {pct(gm_c)}，同行 {pct(peer)}，高 {pp(gap)}。"
        R.append(mk("S06", "信号", "毛利率显著高于同行", gm_c, peer, "≤ 同行 + 8 个百分点",
                    level, note, abs(gap), "0.0%"))

    s7 = divide(ar_c, rev_c)
    if s7 is None:
        R.append(mk("S07", "信号", "应收账款占营业收入比", None, None, "≤ 30%", "无法判断",
                    "缺应收账款或营业收入，没算。"))
    else:
        level = "异常" if s7 > 0.50 else ("关注" if s7 > 0.30 else "正常")
        note = f"应收账款 {money(ar_c)} ÷ 营业收入 {money(rev_c)} = {pct(s7, 2)}。"
        R.append(mk("S07", "信号", "应收账款占营业收入比", s7, None, "≤ 30%；> 50% 异常",
                    level, note, s7, "0.00%"))
    return R


def score_rules(rules):
    s = 100.0
    for r in rules:
        if r["level"] == "异常":
            s -= {"勾稽": 8, "比率": 5, "信号": 6}.get(r["cat"], 5)
        elif r["level"] == "关注":
            s -= 3
    return max(0, int(round(s)))


def verdict(score, rules=None):
    if rules and sum(1 for r in rules if r["level"] == "无法判断") * 2 >= len(rules):
        return "资料不足，一半以上的项目没算，先把缺的科目补上"
    if score >= 85:
        return "财报整体健康，未见重大异常"
    if score >= 70:
        return "基本正常，有几处需要核实"
    if score >= 50:
        return "存在较多问题，建议逐项落实"
    return "风险较高，建议做专项核查"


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

    def save(self, out):
        self.d.save(str(out))


def write_docx(out, ctx, rules, score, vd):
    d = Doc()
    bad = [r for r in rules if r["level"] == "异常"]
    watch = [r for r in rules if r["level"] == "关注"]
    na = [r for r in rules if r["level"] == "无法判断"]
    conv2 = conv_any(ctx["sheets"])
    color = (192, 0, 0) if score < 70 else ((191, 143, 0) if score < 85 else (0, 112, 60))

    d.p("财务报表体检 · 问题清单", 20, "黑体", True, center=True, after=2)
    d.p(f"{ctx['file'].name}　｜　期间 {ctx['period_text']}　｜　金额单位：元",
        9.5, color=(110, 110, 110), center=True, after=8)
    d.p(f"体检总分 {score} / 100"
        + ("（资料不全，仅供参考）" if vd.startswith("资料不足") else "") + f"　{vd}",
        14, "黑体", True, center=True, after=10, color=color)

    d.h("一、结论摘要")
    d.p(f"共检查 {len(rules)} 项：异常 {len(bad)} 项、关注 {len(watch)} 项、无法判断 {len(na)} 项。")
    if bad:
        names = "、".join(f"{r['name']}（{r['cat']}）" for r in bad[:4])
        d.p(f"最该先看：{names}。勾稽差额没对上之前，后面的比率和信号都会带偏差。")
    if watch:
        names = "、".join(r["name"] for r in watch[:4])
        d.p(f"需要留意：{names}。这些不是错账，是数上看着不对劲，要拿明细和业务事实解释。")
    if na:
        d.p(f"没做判断的 {len(na)} 项见第四部分，缺的数补上就能算。")
    d.p("建议顺序：先核勾稽差额 → 再核经营现金流和应收 → 最后看比率趋势和同行对比。")

    order = {"勾稽": 0, "信号": 1, "比率": 2}

    def block(items, title, detail=True):
        d.h(title)
        if not items:
            d.p("没有。")
            return
        for i, r in enumerate(sorted(items, key=lambda x: (order.get(x["cat"], 9), -x["impact"])), 1):
            d.p(f"{i}. 【{r['cat']}】{r['name']}", 11.5, "黑体", True, before=8, after=2)
            d.p("数据：" + r["note"], 10.5, after=1)
            d.p("阈值：" + r["th"], 9, color=(110, 110, 110), after=2)
            d.p("怎么核：", 10.5, "黑体", True, before=3, after=1)
            for j, step in enumerate(VERIFY.get(r["id"], []), 1):
                d.p(f"{j}) {step}", 10.5, after=1)
            why = REASONS.get(r["id"]) or []
            if why:
                d.p("常见原因：" + "；".join(why) + "。", 10.5, after=2)

    block(bad, "二、必须核实的异常")
    block(watch, "三、需要关注")

    d.h("四、资料缺口 / 没做判断的")
    if not na:
        d.p("没有。")
    for r in na:
        d.p(f"· 【{r['cat']}】{r['name']}：{r['note']}", 10.5, after=2)

    d.h("五、体检口径和免责")
    for t in [
        "勾稽：资产 = 负债 + 权益；资产 = 流动 + 非流动；各合计 = 分项之和；利润表上下勾稽；"
        "未分配利润结转；现金流量表期末现金、三段净额、与货币资金对账。差额容差 1 元。",
        "比率：毛利率、净利率、资产负债率、流动比率、速动比率、应收账款周转天数、存货周转天数、"
        "经营现金流/净利润、销售收现比；同比变动超阈值标黄。",
        "信号：其他应收款占比、经营现金流与净利润方向、应收/存货增速差、存贷双高、"
        "毛利率对比同行（需 --peer-gm）。",
        "数据只按表里的数算：没做账证核对、函证、盘点，也没看明细账、合同、银行流水和纳税申报表。",
        ("金额按表头写的单位（千元/万元/亿元）换算成了元。" if conv2 else
         "金额按元计算，表头没写别的单位。"),
    ]:
        d.p("· " + t, 10)
    d.p()
    d.p("本报告是财务报表体检的参考，不构成审计意见；要出审计报告、做尽职调查，请找会计师事务所。",
        10.5, "黑体", True)
    d.save(out)


# ---------- Excel ----------

FILL = {"关注": "FFF2CC", "异常": "FCE4E4", "无法判断": "EDEDED"}


def write_xlsx(out, ctx, rules, score, vd):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    head_fill = PatternFill("solid", fgColor="DCE6F1")
    widths = {"勾稽": [8, 38, 16, 16, 24, 10, 78],
              "比率": [8, 22, 12, 12, 14, 30, 10, 72],
              "信号": [8, 30, 12, 12, 30, 10, 60]}
    heads = {"勾稽": ["编号", "核对项目", "本期差额", "上期差额", "阈值", "结论", "说明"],
             "比率": ["编号", "指标", "本期", "上期", "变动", "阈值", "结论", "说明"],
             "信号": ["编号", "信号", "本期", "上期", "阈值", "结论", "说明"]}

    for n, cat in enumerate(("勾稽", "比率", "信号")):
        ws = wb.active if n == 0 else wb.create_sheet(cat)
        ws.title = cat
        ws["A1"] = f"财务报表体检 · {cat}"
        ws["A1"].font = Font(bold=True, size=13)
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(heads[cat]))
        for j, h in enumerate(heads[cat], 1):
            c = ws.cell(2, j, h)
            c.font = Font(bold=True)
            c.fill = head_fill
            c.alignment = Alignment(horizontal="center", vertical="center")
        ws.freeze_panes = "A3"
        for j, w in enumerate(widths[cat], 1):
            ws.column_dimensions[get_column_letter(j)].width = w

        items = [r for r in rules if r["cat"] == cat]
        for i, r in enumerate(items, 3):
            vals = [r["id"], r["name"], r["cur"], r["prev"]]
            if cat == "比率":
                vals.append(r["chg"])
            vals += [r["th"], r["level"], r["note"]]
            for j, v in enumerate(vals, 1):
                c = ws.cell(i, j, "—" if v is None else v)
                c.alignment = Alignment(vertical="top", wrap_text=(j == len(vals)))
                if j in (3, 4, 5) and v is not None and not isinstance(v, str):
                    if cat == "勾稽":
                        c.number_format = r["fmt"] or "#,##0"
                    elif cat == "比率":
                        c.number_format = r["fmt"] if j in (3, 4) else (
                            r["fmt"].replace("0.0%", "+0.0%;-0.0%").replace("0.00", "+0.00;-0.00")
                            if r["fmt"] else "0.00")
                    else:
                        c.number_format = r["fmt"] or "0.00"
                if j == len(vals) - 1 and r["level"] in FILL:
                    c.fill = PatternFill("solid", fgColor=FILL[r["level"]])
                    c.font = Font(bold=True)
                if cat == "比率" and j == 5 and r["level"] in ("关注", "异常"):
                    c.fill = PatternFill("solid", fgColor=FILL[r["level"]])
            ws.row_dimensions[i].height = 30

    # 总分
    ws = wb.create_sheet("总分")
    ws.column_dimensions["A"].width = 18
    ws.column_dimensions["B"].width = 70
    ws["A1"] = "财务报表体检 · 总分"
    ws["A1"].font = Font(bold=True, size=14)
    ws.merge_cells("A1:B1")
    ws["A3"] = "总分"
    ws["A3"].font = Font(bold=True)
    ws["B3"] = score
    ws["B3"].font = Font(bold=True, size=24)
    ws["A4"] = "总体结论"
    ws["B4"] = vd
    ws["A5"] = "体检期间"
    ws["B5"] = ctx["period_text"]
    ws["A6"] = "数据来源"
    ws["B6"] = f"{ctx['file'].name}（{len(ctx['sheets'])} 张表）"
    ws["A7"] = "金额单位"
    is_unit = (ctx["sheets"].get("is") or {}).get("unit")
    conv = conv_any(ctx["sheets"])
    ws["B7"] = ("元（利润表按万元填报的已换算）" if is_unit == 1e4 else
                ("元（表头写的千元/万元/亿元已换算）" if conv else "元"))
    for r_ in range(3, 8):
        ws.cell(r_, 1).font = Font(bold=True)

    ws["A9"] = "分类统计"
    ws["A9"].font = Font(bold=True, size=12)
    for j, h in enumerate(["类别", "检查项", "正常", "关注", "异常", "无法判断"], 1):
        c = ws.cell(10, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
    row = 11
    for cat in ("勾稽", "比率", "信号"):
        rs = [r for r in rules if r["cat"] == cat]
        ws.cell(row, 1, cat)
        ws.cell(row, 2, len(rs))
        for j, lv in enumerate(("正常", "关注", "异常", "无法判断"), 3):
            ws.cell(row, j, sum(1 for r in rs if r["level"] == lv))
        row += 1
    ws.cell(row, 1, "合计")
    ws.cell(row, 2, len(rules))
    for j, lv in enumerate(("正常", "关注", "异常", "无法判断"), 3):
        ws.cell(row, j, sum(1 for r in rules if r["level"] == lv))

    r0 = row + 2
    ws.cell(r0, 1, "优先处理").font = Font(bold=True, size=12)
    problems = [r for r in rules if r["level"] != "正常"]
    problems.sort(key=lambda x: ({"异常": 0, "关注": 1, "无法判断": 2}[x["level"]],
                                 {"勾稽": 0, "信号": 1, "比率": 2}[x["cat"]], -x["impact"]))
    for i, r in enumerate(problems[:8], r0 + 1):
        ws.cell(i, 1, r["level"])
        ws.cell(i, 2, f"【{r['cat']}】{r['name']}：{trunc(r['note'], 90)}")
        ws.cell(i, 1).fill = PatternFill("solid", fgColor=FILL.get(r["level"], "FFFFFF"))

    r1 = r0 + 10
    ws.cell(r1, 1, "说明").font = Font(bold=True)
    for i, t in enumerate([
        "勾稽差额容差 1 元；差一分钱也说明表里有错。",
        "比率同比变动超阈值的标黄；信号里超过阈值的按关注/异常标色。",
        "只按表里的数算，没做账证核对、函证、盘点。",
        DISCLAIM,
    ], r1 + 1):
        ws.cell(i, 1, "· " + t)
        ws.merge_cells(start_row=i, start_column=1, end_row=i, end_column=2)
        ws.cell(i, 1).alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[i].height = 30 if i == r1 + 4 else 18

    wb.save(str(out))


# ---------- 命令 ----------

def cmd_check(a):
    f = hk.need_file(a.file)
    check_type(f)
    data = load_all(f, overrides(a))
    print(f"检查：{f.name}")
    if data["all"]:
        print("文件里的表：" + "、".join(data["all"]))
    issues = []
    periods = {}
    for kind in ("bs", "is", "cf"):
        sh = data["sheets"].get(kind)
        if not sh:
            why = data["errors"].get(kind, "")
            issues.append(("✘", f"没找到能读的{KIND_NAME[kind]}" + (f"（{why}）" if why else ""),
                           (f"加一张 sheet 叫「{KIND_NAME[kind]}」，第 1 行写「项目」「本期数」「上期数」，"
                            "下面一行一个科目，金额一格一个数；表头前面可以有一两行标题。")))
            continue
        hdr = sh["hdr"]
        print(f"\n【{KIND_NAME[kind]}】sheet「{sh['name']}」")
        cols = []
        if sh["cur_col"] is not None:
            cols.append(f"本期 {sh['cur_col'] + 1} 列「{sh['rows'][hdr][sh['cur_col']]}」")
        if sh["prev_col"] is not None:
            cols.append(f"上期 {sh['prev_col'] + 1} 列「{sh['rows'][hdr][sh['prev_col']]}」")
        u = sh["unit"]
        uc, up = sh.get("unit_cur") or 1.0, sh.get("unit_prev") or 1.0
        uname = unit_name(u)
        print(f"  表头第 {hdr + 1} 行；项目 {sh['item_col'] + 1} 列；" + "　".join(cols))
        src = sh["unit_src"].strip() if sh["unit_src"] else ""
        if (uc, up) != (u, u):
            unit_txt = (f"{unit_name(uc)}（写在本期/上期列的表头里）" if uc == up else
                        f"本期 {unit_name(uc)}、上期 {unit_name(up)}（写在本期/上期列的表头里）")
            src_note = ""
        else:
            unit_txt = uname
            src_note = "" if clean_name(src) == "单位" + uname else (f"（来源：{src}）" if src else "（表里没写，按元）")
        print(f"  单位：{unit_txt}{src_note}"
              + (f"；期间 {sh['period']} 年（{sh['period_text']}）" if sh["period"] else "；期间没写"))
        print(f"  认出 {len(sh['items'])} 个科目；未认出 {len(sh['unknown'])} 行；"
              f"「其中：」明细 {len(sh['subs'])} 行（不计入合计）")
        if sh["period"]:
            periods[kind] = sh["period"]
        if sh["cur_col"] is None:
            issues.append(("✘", f"{KIND_NAME[kind]}没认出本期列",
                           "表头加一列「本期数」（资产负债表写「期末余额」，利润表/现金流量表写「本期数」）。"))
        if sh["prev_col"] is None:
            issues.append(("⚠", f"{KIND_NAME[kind]}没认出上期列",
                           "表头加一列「上期数」（资产负债表写「年初余额」，利润表和现金流量表写「上期数」）；"
                           "没有上期就只能做单期体检，比率没有同比。"))
        missing = [(k, lab) for k, lab in NEED[kind] if k not in sh["items"]]
        if missing:
            lv = "✘" if kind == "bs" and any(k in ("assets_total", "liab_total", "equity_total")
                                             for k, _ in missing) else "⚠"
            names = "、".join(lab for _, lab in missing)
            issues.append((lv, f"{KIND_NAME[kind]}缺科目：{names}",
                           NAME_FIX[kind] + "；名字差一个字也认不出，按上面的写法改。"))
        for key, name, row, old in sh["dups"]:
            issues.append(("⚠", f"{KIND_NAME[kind]}里「{LABEL.get(key, name)}」出现了两次"
                                 f"（第 {old} 行和第 {row} 行）",
                           "删掉重复的那行；两行金额不一样的，先确认哪行是本期、哪行是上期。"))
        if sh["unknown"]:
            names = "、".join(f"第 {x['row']} 行「{x['raw']}」" for x in sh["unknown"][:5])
            issues.append(("·", f"{KIND_NAME[kind]}有 {len(sh['unknown'])} 行没认出：{names}"
                                 + (" 等" if len(sh["unknown"]) > 5 else ""),
                           "不影响体检；如果它是某个合计的分项，把名字改成标准写法，否则合计对不上它。"))
        if sh["text_cells"]:
            issues.append(("⚠", f"{KIND_NAME[kind]}有 {sh['text_cells']} 个格子是文本格式的数字",
                           "已按数字读出来；建议在 Excel 里选中金额列，转成数值格式，避免以后公式算不到。"))
        vals = [it["cur"] for it in sh["items"].values() if it["cur"] is not None]
        if vals and u == 1.0:
            s = sorted(abs(x) for x in vals)
            med = s[len(s) // 2]
            if 0 < med < 500:
                issues.append(("⚠", f"{KIND_NAME[kind]}金额中位数只有 {med:,.0f}，像是按「万元」填的",
                               "如果单位是万元，把表头或标题里的「单位：元」改成「单位：万元」，"
                               "技能会自动乘 10000；不改的话金额会小 10000 倍。"))
        if sh["cur_col"] is not None and sh["prev_col"] is not None:
            same = sum(1 for it in sh["items"].values()
                       if it["cur"] is not None and it["cur"] == it["prev"])
            if same and same == len([1 for it in sh["items"].values() if it["cur"] is not None]):
                issues.append(("⚠", f"{KIND_NAME[kind]}本期和上期的数完全一样",
                               "确认上期列没复制错；如果就是没变，忽略这条。"))
        if not sh["items"]:
            issues.append(("✘", f"{KIND_NAME[kind]}没读到任何科目",
                           "确认识别到的项目列是本期的科目名；表里如果是公式，先用 Excel 打开另存一次。"))

    if len(periods) > 1 and len(set(periods.values())) > 1:
        txt = "、".join(f"{KIND_NAME[k]} {periods[k]} 年" for k in ("bs", "is", "cf") if k in periods)
        issues.append(("✘", f"三张表的期间不一致：{txt}",
                       "把三张表改成同一个会计期间：资产负债表用期末日（2024年12月31日），"
                       "利润表和现金流量表用同一年度（2024年度）。"))
    elif periods and len(periods) < 3:
        issues.append(("·", "有的表没写期间，没法和另外两张对",
                       "在标题里写上「2024年度」或「2024年12月31日」，方便确认三张表是同一期。"))

    print()
    for lv, title, fix in issues:
        print(f"{lv} {title}")
        print(f"   怎么补：{fix}\n")
    if not issues:
        print("✔ 表头、科目、期间都没问题，可以直接跑：audit " + f.name)
    else:
        n_bad = sum(1 for x in issues if x[0] == "✘")
        print(f"共 {len(issues)} 条：✘ {n_bad} 条必须改，其余留意。改完再跑：audit {f.name}")
    return 0


def cmd_audit(a):
    f = hk.need_file(a.file)
    check_type(f)
    data = load_all(f, overrides(a), need_bs=True)
    ctx = {"file": f, "sheets": data["sheets"], "dividend": a.dividend or 0.0,
           "peer_gm": parse_pct(a.peer_gm)}
    bs = data["sheets"]["bs"]
    ctx["period_text"] = (f"{bs['period']} 年（上期 {bs['period'] - 1} 年）" if bs["period"]
                          else "期间没写")
    rules = evaluate(ctx)
    score = score_rules(rules)
    vd = verdict(score, rules)

    print(f"读到：{f.name}（{len(data['sheets'])} 张表："
          + "、".join(KIND_NAME[k] for k in ("bs", "is", "cf") if k in data["sheets"]) + "）")
    if data["missing"]:
        print("缺：" + "、".join(KIND_NAME[k] for k in data["missing"]) + "（相关规则标成无法判断）")
    units = []
    for kind in ("bs", "is", "cf"):
        sh = data["sheets"].get(kind)
        if sh:
            uname = unit_name(sh.get("unit_cur") or sh["unit"])
            units.append(f"{KIND_NAME[kind]}{uname}")
    conv = conv_any(data["sheets"])
    print(f"期间：{ctx['period_text']}　｜　单位：" + "、".join(units)
          + ("（已换算成元）" if conv else ""))
    at = (bs["items"].get("assets_total") or {}).get("cur")
    if at == 0:
        print("⚠ 资产总计是 0：先确认这张表到底填了没有，空表体检没有意义。")
    print()

    for cat, title in (("勾稽", "勾稽"), ("比率", "比率"), ("信号", "信号")):
        rs = [r for r in rules if r["cat"] == cat]
        print(f"== {title} {len(rs)} 项 ==")
        head = ["编号", "项目", "本期", "上期", "结论"]
        rows = []
        for r in rs:
            if cat == "勾稽":
                a1, a2 = sgn(r["cur"]) if r["cur"] is not None else "—", \
                    sgn(r["prev"]) if r["prev"] is not None else "—"
            elif cat == "比率":
                a1, a2 = fmt_val(r, r["cur"]), fmt_val(r, r["prev"])
            else:
                a1, a2 = fmt_val(r, r["cur"]), fmt_val(r, r["prev"])
            rows.append([r["id"], trunc(r["name"], 40), a1, a2, r["level"]])
        print_table(head, rows, ["l", "l", "r", "r", "l"])
        print()
        for r in rs:
            if r["level"] in ("异常", "关注", "无法判断"):
                mark = {"异常": "✘", "关注": "⚠", "无法判断": "·"}[r["level"]]
                print(f"{mark} {r['id']} {r['name']}：{trunc(r['note'], 70)}")
        print()

    bad = [r for r in rules if r["level"] == "异常"]
    watch = [r for r in rules if r["level"] == "关注"]
    na = [r for r in rules if r["level"] == "无法判断"]
    print(f"总分：{score} / 100 — {vd}")
    print(f"异常 {len(bad)} 项、关注 {len(watch)} 项、无法判断 {len(na)} 项、正常 {len(rules) - len(bad) - len(watch) - len(na)} 项")
    if bad:
        print("先处理：" + "；".join(r["name"] for r in bad[:3]))
    print()

    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xlsx = hk.new_path(outdir / "财报体检.xlsx")
    docx = hk.new_path(outdir / "问题清单.docx")
    write_xlsx(xlsx, ctx, rules, score, vd)
    write_docx(docx, ctx, rules, score, vd)
    print("已出：")
    print(f"  {xlsx}")
    print(f"  {docx}")
    print("\n下一步：先按问题清单把勾稽差额对平，再拿明细账核应收、存货和现金流；")
    print("要汇报 PPT，把问题清单交给 hopkit-report-ppt；报表是图片/PDF 的，先转 hopkit-table-scan。")
    print("\n" + DISCLAIM)
    return 0


def fmt_val(r, x):
    if x is None:
        return "—"
    fmt = r.get("fmt") or ""
    if "%" in fmt:
        return pct(x, 2 if "0.00%" in fmt else 1)
    if fmt == "0.0":
        return f"{x:.1f}"
    if fmt == "0.00":
        return f"{x:.2f}"
    return money(x)


# ---------- 示例 ----------

def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "财务报表.xlsx")
    wb = Workbook()

    def setup(ws, title, unit, when, head):
        ws["A1"] = title
        ws["A1"].font = Font(bold=True, size=14)
        ws["A2"] = "编制单位：示例科技有限公司（数字为示例，仅用于试技能）"
        ws["A2"].font = Font(size=9, color="808080")
        ws["E1"] = when
        ws["E1"].font = Font(size=9, color="808080")
        ws["D2"] = f"单位：{unit}"
        ws["D2"].font = Font(size=9, color="808080")
        for j, h in enumerate(head, 1):
            c = ws.cell(3, j, h)
            c.font = Font(bold=True)
            c.fill = PatternFill("solid", fgColor="DCE6F1")
            c.alignment = Alignment(horizontal="center")
        ws.column_dimensions["A"].width = 42
        ws.column_dimensions["B"].width = 16
        ws.column_dimensions["C"].width = 16
        ws.freeze_panes = "A4"

    def put(ws, r, name, cur, prev, style="item", fmt="#,##0.00"):
        c = ws.cell(r, 1, name)
        if style == "section":
            c.font = Font(bold=True, color="1F4E79")
            return
        if style == "total":
            c.font = Font(bold=True)
        if style == "sub":
            c.font = Font(size=9, color="808080")
        for j, v in ((2, cur), (3, prev)):
            x = ws.cell(r, j, v)
            x.number_format = fmt
            if style in ("total", "sub"):
                x.font = Font(bold=(style == "total"), size=9 if style == "sub" else 11)
        if style == "total":
            for j in (1, 2, 3):
                ws.cell(r, j).fill = PatternFill("solid", fgColor="F2F2F2")

    # 资产负债表（元）
    ws = wb.active
    ws.title = "资产负债表"
    setup(ws, "资产负债表", "元", "2024年12月31日", ["项目", "本期数", "上期数"])
    rows = [
        ("流动资产：", None, None, "section"),
        ("货币资金", 8780000, 7900000, "item"),
        ("应收账款", 6200000, 4600000, "item"),
        ("其中：应收关联方款项", 1200000, 900000, "sub"),
        ("其他应收款（往来款）", 2400000, 1300000, "item"),
        ("预付款项", 650000, 400000, "item"),
        ("存货（净额）", 5100000, 4300000, "item"),
        ("流动资产合计", 22930000, 18500000, "total"),
        ("非流动资产：", None, None, "section"),
        ("固定资产", 20090000, 12800000, "item"),
        ("无形资产", 800000, 800000, "item"),
        ("非流动资产合计", 20890000, 13600000, "total"),
        ("资产总计", 43820000, 32100000, "total"),
        ("流动负债：", None, None, "section"),
        ("短期借款", 6140000, 2000000, "item"),
        ("应付账款", 3800000, 3200000, "item"),
        ("应付职工薪酬", 900000, 800000, "item"),
        ("其他应付款", 600000, 500000, "item"),
        ("流动负债合计", 11440000, 6500000, "total"),
        ("非流动负债：", None, None, "section"),
        ("长期借款", 3000000, 3000000, "item"),
        ("非流动负债合计", 3000000, 3000000, "total"),
        ("负债合计", 14440000, 9500000, "total"),
        ("所有者权益：", None, None, "section"),
        ("实收资本(或股本)", 15000000, 15000000, "item"),
        ("未分配利润", 14380000, 7600000, "item"),
        ("所有者权益（或股东权益）合计", 29380000, 22600000, "total"),
        ("负债和所有者权益（或股东权益）总计", 43820000, 32100000, "total"),
    ]
    for i, (n, cu, pr, st) in enumerate(rows, 4):
        put(ws, i, n, cu, pr, st)

    # 利润表（万元）
    ws = wb.create_sheet("利润表")
    setup(ws, "利润表", "万元", "2024年度", ["项目", "本期数", "上期数"])
    rows = [
        ("一、营业收入", 4200.00, 3350.00, "item"),
        ("减：营业成本", 2460.00, 1940.00, "item"),
        ("税金及附加", 38.00, 31.00, "item"),
        ("销售费用", 420.00, 340.00, "item"),
        ("管理费用", 310.00, 270.00, "item"),
        ("研发费用", 120.00, 90.00, "item"),
        ("财务费用", 46.00, 38.00, "item"),
        ("二、营业利润（亏损以“-”号填列）", 806.00, 641.00, "total"),
        ("加：营业外收入", 12.00, 6.00, "item"),
        ("减：营业外支出", 8.00, 5.00, "item"),
        ("三、利润总额（亏损总额以“-”号填列）", 810.00, 642.00, "total"),
        ("减：所得税费用", 162.00, 128.40, "item"),
        ("四、净利润（净亏损以“-”号填列）", 648.00, 513.60, "total"),
    ]
    for i, (n, cu, pr, st) in enumerate(rows, 4):
        put(ws, i, n, cu, pr, st)

    # 现金流量表（元）
    ws = wb.create_sheet("现金流量表")
    setup(ws, "现金流量表", "元", "2024年度", ["项目", "本期数", "上期数"])
    rows = [
        ("一、经营活动产生的现金流量：", None, None, "section"),
        ("销售商品、提供劳务收到的现金", 37200000, 35200000, "item"),
        ("购买商品、接受劳务支付的现金", 25400000, 22000000, "item"),
        ("支付给职工以及为职工支付的现金", 6400000, 5900000, "item"),
        ("支付的各项税费", 2700000, 2600000, "item"),
        ("支付其他与经营活动有关的现金", 600000, 400000, "item"),
        ("经营活动现金流出小计", 35100000, 30900000, "total"),
        ("经营活动产生的现金流量净额", 2100000, 4300000, "total"),
        ("二、投资活动产生的现金流量：", None, None, "section"),
        ("购建固定资产、无形资产和其他长期资产支付的现金", 5000000, 2800000, "item"),
        ("投资活动产生的现金流量净额", -5000000, -2800000, "total"),
        ("三、筹资活动产生的现金流量：", None, None, "section"),
        ("取得借款收到的现金", 4500000, 400000, "item"),
        ("偿还债务支付的现金", 360000, 800000, "item"),
        ("分配股利、利润或偿付利息支付的现金", 360000, 200000, "item"),
        ("筹资活动产生的现金流量净额", 3780000, -600000, "total"),
        ("四、现金及现金等价物净增加额", 880000, 900000, "total"),
        ("加：期初现金及现金等价物余额", 7900000, 7000000, "item"),
        ("五、期末现金及现金等价物余额", 8820000, 7900000, "total"),
    ]
    for i, (n, cu, pr, st) in enumerate(rows, 4):
        put(ws, i, n, cu, pr, st)

    wb.save(str(out))
    print(f"已存：{out}")
    print("三张表、两年数据（本期 2024、上期 2023）。资产负债表和现金流量表按元，利润表按万元，用来试单位换算。")
    print("故意埋了 3 处勾稽错误，看 audit 能不能找出来：")
    print("  · 流动资产合计 22,930,000，五个分项加起来其实是 23,130,000（少 200,000）")
    print("  · 现金流量表期末现金 8,820,000，比「期初 7,900,000 + 净增加额 880,000」多 40,000")
    print("  · 未分配利润 14,380,000，比「期初 7,600,000 + 净利润 6,480,000」多 300,000")
    print("\n接着跑：check 财务报表.xlsx　和　audit 财务报表.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读财务报表、能写体检表")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '?')}：能写问题清单")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    print("这个技能在本机运行：不联网、不用 Key、不上传报表，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="fa.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("check", help="校验表头、科目、期间，逐条说怎么补")
    c.add_argument("file")
    c.add_argument("--sheet-bs", help="资产负债表在哪张 sheet")
    c.add_argument("--sheet-is", help="利润表在哪张 sheet")
    c.add_argument("--sheet-cf", help="现金流量表在哪张 sheet")

    c = s.add_parser("audit", help="体检：勾稽、比率、信号，出 Excel 和 Word")
    c.add_argument("file")
    c.add_argument("--sheet-bs")
    c.add_argument("--sheet-is")
    c.add_argument("--sheet-cf")
    c.add_argument("--dividend", type=float, default=0.0, help="本期分红/利润分配（元，含提取盈余公积）")
    c.add_argument("--peer-gm", help="同行毛利率，写 35 表示 35%%")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("sample", help="造一份示例财务报表（三张表、两年、3 处勾稽错误）")
    c.add_argument("--out")

    return hk.run(p, {"check": cmd_check, "audit": cmd_audit, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
