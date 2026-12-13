"""渠道费用核销：读渠道预算表（渠道、活动、预算金额、期间）、费用申请（申请号、渠道、活动、
申请金额、申请日、申请人）和核销记录（核销号、申请号、核销金额、发票号、核销日），
按渠道 + 活动算已申请、已核销、预算执行率、申请占用率和余额，每张申请算核销率，
标超预算、核销超申请、申请 60 天未核销、发票号重复、核销申请号对不上、渠道活动不在预算表、
申请金额为负。出预算执行表、申请核销明细、异常清单三份 Excel。全部在本机算，不联网、不调模型。"""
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

DISCLAIM = ("预算执行表只按表里的数算：预算以财务核定为准，核销以发票和付款回单为准；"
            "执行率、占用率、余额是账面数，超预算提示不等于已经超支。")

STALE_DAYS = 60          # 申请多少天没核销完要提醒
CENT = Decimal("0.01")
RATIO = Decimal("0.0001")
Z = Decimal("0")

# ---------- 表头 ----------

BUDGET_ALIASES = {
    "channel": ("渠道", "渠道名称", "投放渠道", "媒体", "平台", "媒体渠道", "渠道分类"),
    "activity": ("活动", "活动名称", "活动主题", "项目", "项目名称", "促销活动", "投放活动"),
    "budget": ("预算金额", "预算", "预算数", "额度", "核定预算", "年度预算", "计划金额",
               "预算（元）", "核定金额"),
    "period": ("期间", "预算期间", "活动期间", "执行期间", "周期", "时间段", "投放期间"),
    "note": ("备注", "说明"),
}
BUDGET_ORDER = ["channel", "activity", "budget", "period", "note"]
BUDGET_NAME = {"channel": "渠道", "activity": "活动", "budget": "预算金额", "period": "期间",
               "note": "备注"}

APP_ALIASES = {
    "no": ("申请号", "申请编号", "申请单号", "费用申请号", "申请单编号", "单据号"),
    "channel": ("渠道", "渠道名称", "投放渠道", "媒体", "平台", "媒体渠道"),
    "activity": ("活动", "活动名称", "项目", "项目名称", "促销活动"),
    "amount": ("申请金额", "申请额度", "费用金额", "申报金额", "预算申请金额", "金额",
               "申请金额（元）"),
    "date": ("申请日", "申请日期", "提交日期", "申报日期", "日期"),
    "applicant": ("申请人", "经办人", "提交人", "负责人", "申请人姓名"),
    "note": ("备注", "说明"),
}
APP_ORDER = ["no", "channel", "activity", "amount", "date", "applicant", "note"]
APP_NAME = {"no": "申请号", "channel": "渠道", "activity": "活动", "amount": "申请金额",
            "date": "申请日", "applicant": "申请人", "note": "备注"}

REC_ALIASES = {
    "no": ("核销号", "核销编号", "核销单号", "结算号", "付款单号", "单据号"),
    "app": ("申请号", "关联申请号", "对应申请号", "原申请号", "申请单号", "关联单号"),
    "amount": ("核销金额", "结算金额", "实付金额", "付款金额", "核销数", "金额",
               "核销金额（元）"),
    "invoice": ("发票号", "发票号码", "发票编号", "票据号", "发票"),
    "date": ("核销日期", "核销日", "结算日期", "付款日期", "日期"),
    "note": ("备注", "说明"),
}
REC_ORDER = ["no", "app", "amount", "invoice", "date", "note"]
REC_NAME = {"no": "核销号", "app": "申请号", "amount": "核销金额", "invoice": "发票号",
            "date": "核销日期", "note": "备注"}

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


def score_role(role, cols):
    if not cols:
        return -1
    if role == "budget":
        if "budget" not in cols:
            return -1
        if "channel" not in cols and "activity" not in cols:
            return -1
        return 10 + len(cols) + (3 if "activity" in cols else 0) + (2 if "channel" in cols else 0)
    if role == "app":
        if "no" not in cols or "amount" not in cols:
            return -1
        if "channel" not in cols and "activity" not in cols:
            return -1
        return 10 + len(cols) + (3 if "date" in cols else 0) + (2 if "channel" in cols else 0)
    if role == "rec":
        if "app" not in cols or "amount" not in cols or "no" not in cols:
            return -1
        return 12 + len(cols) + (4 if "invoice" in cols else 0)
    return -1


SCHEMAS = {"budget": (BUDGET_ALIASES, BUDGET_ORDER, BUDGET_NAME),
           "app": (APP_ALIASES, APP_ORDER, APP_NAME),
           "rec": (REC_ALIASES, REC_ORDER, REC_NAME)}


def find_header(rows, role):
    aliases, order, _ = SCHEMAS[role]
    best = (-1, None, {})
    for i, r in enumerate(rows[:20]):
        cols = detect_columns(r, aliases, order)
        sc = score_role(role, cols)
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


# ---------- 日期和金额 ----------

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
    for ch in ("￥", "¥", "元", "RMB", "rmb", ",", "，", " ", " ", "　"):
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


def q4(x):
    return (x if isinstance(x, Decimal) else Decimal(str(x))).quantize(RATIO, rounding=ROUND_HALF_UP)


def dsum(xs):
    return q(sum(xs, Z))


def money(x):
    return "—" if x is None else f"{x:,.2f}"


def pct(x, nd=1):
    return "—" if x is None else f"{(x * 100):.{nd}f}%"


def fmt_d(d):
    return "" if d is None else d.isoformat()


# ---------- 解析 ----------

def _cell(row, cols, role):
    j = cols.get(role)
    return row[j] if j is not None and j < len(row) else None


def parse_budgets(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []
        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        first = str(_cell(row, cols, "activity") or _cell(row, cols, "channel") or "").strip()
        if first.startswith(("合计", "小计", "总计", "本页合计")):
            continue
        out.append({"row": i + 1,
                    "channel": str(_cell(row, cols, "channel") or "").strip(),
                    "activity": str(_cell(row, cols, "activity") or "").strip(),
                    "budget": to_dec(_cell(row, cols, "budget")),
                    "period": str(_cell(row, cols, "period") or "").strip(),
                    "note": str(_cell(row, cols, "note") or "").strip()})
    return out


def parse_apps(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []
        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        first = str(_cell(row, cols, "channel") or _cell(row, cols, "activity") or "").strip()
        if first.startswith(("合计", "小计", "总计", "本页合计")):
            continue
        out.append({"row": i + 1,
                    "no": str(_cell(row, cols, "no") or "").strip(),
                    "channel": str(_cell(row, cols, "channel") or "").strip(),
                    "activity": str(_cell(row, cols, "activity") or "").strip(),
                    "amount": to_dec(_cell(row, cols, "amount")),
                    "date": parse_date(_cell(row, cols, "date")),
                    "applicant": str(_cell(row, cols, "applicant") or "").strip(),
                    "note": str(_cell(row, cols, "note") or "").strip()})
    for a in out:
        a["amount"] = q(a["amount"]) if a["amount"] is not None else None
    return out


def parse_recs(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []
        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        first = str(_cell(row, cols, "app") or "").strip()
        if first.startswith(("合计", "小计", "总计", "本页合计")):
            continue
        out.append({"row": i + 1,
                    "no": str(_cell(row, cols, "no") or "").strip(),
                    "app": str(_cell(row, cols, "app") or "").strip(),
                    "amount": to_dec(_cell(row, cols, "amount")),
                    "invoice": str(_cell(row, cols, "invoice") or "").strip(),
                    "date": parse_date(_cell(row, cols, "date")),
                    "note": str(_cell(row, cols, "note") or "").strip()})
    for r in out:
        r["amount"] = q(r["amount"]) if r["amount"] is not None else None
    return out


# ---------- 计算 ----------

def recon(budgets, apps, recs, today, stale=STALE_DAYS):
    problems = []

    def add(lv, cat, who, what, fix, amount=None, row=None):
        problems.append({"lv": lv, "cat": cat, "who": who, "what": what, "fix": fix,
                         "amount": amount, "row": row})

    # 预算
    bkeys, order = {}, []
    for b in budgets:
        k = (norm(b["channel"]), norm(b["activity"]))
        if not k[0] or not k[1]:
            add("⚠", "预算", "预算表", f"第 {b['row']} 行预算没写渠道或活动",
                "渠道和活动两列都要填：汇总、对申请都按这两列配对", row=b["row"])
            continue
        if k in bkeys:
            add("⚠", "预算", f"{b['channel']} / {b['activity']}",
                f"预算表里第 {b['row']} 行和前面重复了同一个渠道 + 活动",
                "一个渠道 + 活动只留一行预算；要拆成几个期间就写进期间列",
                amount=b["budget"], row=b["row"])
            if b["budget"] is not None:
                bkeys[k]["budget"] = q((bkeys[k]["budget"] or Z) + b["budget"])
            continue
        bkeys[k] = {"key": k, "channel": b["channel"], "activity": b["activity"],
                    "period": b["period"], "budget": b["budget"], "row": b["row"], "apps": []}
        order.append(k)

    # 申请
    app_index = {}
    for a in apps:
        n = norm(a["no"])
        if not a["no"]:
            add("⚠", "申请", f"第 {a['row']} 行", "申请号空着",
                "补上申请号：核销记录靠它对上申请", row=a["row"])
        elif n in app_index:
            add("⚠", "申请", a["no"], f"申请号重复（第 {app_index[n]['row']} 行和第 {a['row']} 行）",
                "一个申请号只能出现一次，重号会让核销金额加两遍", row=a["row"])
        else:
            app_index[n] = a
        k = (norm(a["channel"]), norm(a["activity"]))
        a["key"] = k if (k[0] and k[1]) else None
        a["recs"] = []
        a["settled"] = Z
        if a["key"] is None:
            add("⚠", "申请", a["no"] or f"第 {a['row']} 行", "申请没写渠道或活动",
                "渠道、活动两列都要填：不然没法对到预算", row=a["row"])

    external = []
    for a in apps:
        if a["key"] in bkeys:
            bkeys[a["key"]]["apps"].append(a)
        else:
            external.append(a)

    # 核销
    orphan = []
    for r in recs:
        if r["amount"] is None:
            add("✘", "核销", r["no"] or f"第 {r['row']} 行", f"核销金额认不出：第 {r['row']} 行",
                "只写数字（12000 或 12,000.00）", row=r["row"])
        elif r["amount"] <= 0:
            add("✘", "核销", r["no"] or f"第 {r['row']} 行",
                f"核销金额是 {money(r['amount'])}，不是正数",
                "核销金额一律写正数；退款、冲销单独记，别用负数混在核销里",
                amount=r["amount"], row=r["row"])
        if not r["invoice"]:
            add("·", "核销", r["no"] or f"第 {r['row']} 行", "核销没写发票号",
                "补上发票号：查重和付款对账都靠它", row=r["row"])
        a = app_index.get(norm(r["app"]))
        r["match"] = a
        if a is None:
            orphan.append(r)
            add("✘", "核销", r["no"] or f"第 {r['row']} 行",
                f"核销的申请号「{r['app']}」在费用申请里找不到"
                f"（{money(r['amount'])} 元没对上申请）",
                "核对申请号是不是抄错了；确实找不到的，这笔核销不进预算执行表，"
                "先补申请单再核销", amount=r["amount"], row=r["row"])
            continue
        if r["amount"] is not None and r["amount"] > 0:
            a["settled"] = q(a["settled"] + r["amount"])
        a["recs"].append(r)

    # 每张申请
    for a in apps:
        a["unsettled"] = Z
        a["rate"] = None
        a["days"] = (today - a["date"]).days if a["date"] else None
        if a["amount"] is None:
            add("✘", "申请", a["no"] or f"第 {a['row']} 行", "申请金额认不出",
                "只写数字，别写「五万」「约 5 万」", row=a["row"])
        elif a["amount"] <= 0:
            add("✘", "申请", a["no"] or f"第 {a['row']} 行",
                f"申请金额是 {money(a['amount'])}，不是正数",
                "申请金额一律写正数；冲销、红冲单独走流程，别在申请里填负数"
                "（这条不计入申请合计）", amount=a["amount"], row=a["row"])
        if a["date"] is None:
            add("⚠", "申请", a["no"] or f"第 {a['row']} 行", "申请日为空或认不出",
                "补上申请日期：算挂账天数、查 60 天未核销都靠它", row=a["row"])
        if a["amount"] is not None and a["amount"] > 0:
            a["unsettled"] = q(max(a["amount"] - a["settled"], Z))
            a["rate"] = q4(a["settled"] / a["amount"])
            if a["settled"] > a["amount"]:
                add("✘", "核销", a["no"],
                    f"核销合计 {money(a['settled'])} 超过申请 {money(a['amount'])}，"
                    f"多 {money(q(a['settled'] - a['amount']))}",
                    "核销不能超过申请金额：多出来的要么是重复核销，要么是申请漏报了追加金额，"
                    "核对发票和付款回单", amount=q(a["settled"] - a["amount"]), row=a["row"])
            elif a["unsettled"] > 0 and a["days"] is not None and a["days"] > stale:
                add("⚠", "核销", a["no"],
                    f"申请 {a['days']} 天了还没核销完（已核销 {money(a['settled'])}，"
                    f"未核销 {money(a['unsettled'])}，超过 {stale} 天）",
                    "催发票和结算：长期挂着的申请要么补核销，要么把没用完的额度释放掉，"
                    f"别一直占着预算（--stale-days 可以改这个天数）",
                    amount=a["unsettled"], row=a["row"])
        if a["key"] not in bkeys:
            add("⚠", "预算", a["no"] or f"第 {a['row']} 行",
                f"渠道「{a['channel'] or '（空）'}」活动「{a['activity'] or '（空）'}」"
                "不在预算表里" + (f"，申请 {money(a['amount'])} 元按预算外处理"
                                  if a["amount"] is not None else ""),
                "在预算表里补一行（渠道、活动、预算金额、期间），或者核对活动和渠道的写法"
                "是不是和预算表不一致（多一个空格、简写全称都可能对不上）",
                amount=a["amount"], row=a["row"])

    # 发票号重复
    inv = {}
    for r in recs:
        if r["invoice"]:
            inv.setdefault(norm(r["invoice"]), []).append(r)
    for _k, rs in inv.items():
        if len(rs) > 1:
            rws = "、".join(str(x["row"]) for x in rs)
            add("⚠", "核销", rs[0]["invoice"],
                f"发票号「{rs[0]['invoice']}」出现 {len(rs)} 次（第 {rws} 行，"
                f"合计 {money(dsum(x['amount'] or Z for x in rs))} 元）",
                "同一张发票只能核销一次：同一张发票分摊到多张申请的，备注写清分摊金额；"
                "不是分摊的，多半是重复报销", amount=dsum(x["amount"] or Z for x in rs),
                row=rs[0]["row"])

    # 按渠道 + 活动算执行
    exec_rows = []
    for k in order:
        b = bkeys[k]
        budget = b["budget"]
        applied = dsum(a["amount"] for a in b["apps"]
                       if a["amount"] is not None and a["amount"] > 0)
        settled = dsum(a["settled"] for a in b["apps"])
        row = dict(b)
        row.update({"applied": applied, "settled": settled,
                    "exec_rate": q4(settled / budget) if (budget and budget > 0) else None,
                    "use_rate": q4(applied / budget) if (budget and budget > 0) else None,
                    "free_by_apply": q(budget - applied) if budget is not None else None,
                    "left": q(budget - settled) if budget is not None else None,
                    "n_app": len([a for a in b["apps"]
                                  if a["amount"] is not None and a["amount"] > 0]),
                    "n_rec": sum(len(a["recs"]) for a in b["apps"])})
        flags = []
        if budget is None or budget <= 0:
            add("⚠", "预算", f"{b['channel']} / {b['activity']}",
                f"预算金额是{'' if budget is None else ' 0'}，执行率算不了",
                "补上预算金额：执行率、余额都按它算")
        else:
            if applied > budget:
                flags.append("超预算(申请)")
                add("✘", "预算", f"{b['channel']} / {b['activity']}",
                    f"申请合计 {money(applied)} 超过预算 {money(budget)}，"
                    f"超 {money(q(applied - budget))}（占用率 {pct(row['use_rate'])}）",
                    "要么追加预算，要么把申请压下来：申请都超了，后面核销一定超",
                    amount=q(applied - budget), row=b["row"])
            if settled > budget:
                flags.append("超预算(核销)")
                add("✘", "预算", f"{b['channel']} / {b['activity']}",
                    f"核销合计 {money(settled)} 超过预算 {money(budget)}，"
                    f"超 {money(q(settled - budget))}（执行率 {pct(row['exec_rate'])}）",
                    "已经花超了：核对是不是重复核销或串了活动，超出的部分按制度补审批",
                    amount=q(settled - budget), row=b["row"])
        row["flag"] = "、".join(flags)
        exec_rows.append(row)

    # 按渠道汇总
    chans, ch_order = {}, []
    for row in exec_rows:
        cn = norm(row["channel"])
        if cn not in chans:
            chans[cn] = {"channel": row["channel"], "budget": Z, "applied": Z, "settled": Z,
                         "n_act": 0, "n_app": 0, "n_rec": 0}
            ch_order.append(cn)
        c = chans[cn]
        c["budget"] = q(c["budget"] + (row["budget"] or Z))
        c["applied"] = q(c["applied"] + row["applied"])
        c["settled"] = q(c["settled"] + row["settled"])
        c["n_act"] += 1
        c["n_app"] += row["n_app"]
        c["n_rec"] += row["n_rec"]
    for c in chans.values():
        c["exec_rate"] = q4(c["settled"] / c["budget"]) if c["budget"] > 0 else None
        c["use_rate"] = q4(c["applied"] / c["budget"]) if c["budget"] > 0 else None
        c["left"] = q(c["budget"] - c["settled"])

    tot_budget = dsum(r["budget"] or Z for r in exec_rows)
    tot_applied = dsum(r["applied"] for r in exec_rows)
    tot_settled = dsum(r["settled"] for r in exec_rows)
    tot_unsettled = dsum(a["unsettled"] for a in apps)
    orphan_amt = dsum(r["amount"] or Z for r in orphan)
    ext_amt = dsum(a["amount"] or Z for a in external if a["amount"] is not None)

    order_lv = {"✘": 0, "⚠": 1, "·": 2}
    problems.sort(key=lambda p: (order_lv[p["lv"]], p["row"] or 0))

    return {
        "budgets": budgets, "apps": apps, "recs": recs,
        "exec": exec_rows, "chans": [chans[k] for k in ch_order],
        "external": external, "orphan": orphan, "orphan_amt": orphan_amt, "ext_amt": ext_amt,
        "problems": problems,
        "tot_budget": tot_budget, "tot_applied": tot_applied, "tot_settled": tot_settled,
        "tot_unsettled": tot_unsettled,
        "exec_rate": q4(tot_settled / tot_budget) if tot_budget > 0 else None,
        "use_rate": q4(tot_applied / tot_budget) if tot_budget > 0 else None,
        "stale": stale,
    }


def app_status(a):
    if a["amount"] is None or a["amount"] <= 0:
        return "金额异常"
    if a["settled"] > a["amount"]:
        return "超申请"
    if a["settled"] == a["amount"]:
        return "已结清"
    if a["settled"] == 0:
        return "未核销"
    return "部分核销"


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
        print("  ".join(pad(v, widths[i], right=(i > 0 and bool(re.fullmatch(r"-?[\d,.]+%?", str(v)))))
                       for i, v in enumerate(r)))


# ---------- Excel ----------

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
        "wrap": Alignment(vertical="top", wrap_text=True),
        "bold": Font(bold=True),
    }


def build_budget_xlsx(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Font
    from openpyxl.utils import get_column_letter
    S = _styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "渠道活动执行"
    head = ["渠道", "活动", "期间", "预算金额", "已申请", "申请占用率", "已核销", "预算执行率",
            "可用（预算−申请）", "余额（预算−核销）", "状态"]
    ws.append([f"渠道费用预算执行表（预算 {money(res['tot_budget'])} 元，已申请 "
               f"{money(res['tot_applied'])} 元，已核销 {money(res['tot_settled'])} 元）"])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append([meta["note"]])
    ws.append(head)
    for j, _ in enumerate(head, 1):
        c = ws.cell(3, j)
        c.font = S["bold"]
        c.fill = S["head"]
        c.alignment = S["center"]
        c.border = S["box"]
    for i, r in enumerate(res["exec"], 4):
        ws.cell(i, 1, r["channel"])
        ws.cell(i, 2, r["activity"])
        ws.cell(i, 3, r["period"])
        ws.cell(i, 4, float(r["budget"]) if r["budget"] is not None else None)
        ws.cell(i, 5, float(r["applied"]))
        ws.cell(i, 6, float(r["use_rate"]) if r["use_rate"] is not None else None)
        ws.cell(i, 7, float(r["settled"]))
        ws.cell(i, 8, float(r["exec_rate"]) if r["exec_rate"] is not None else None)
        ws.cell(i, 9, float(r["free_by_apply"]) if r["free_by_apply"] is not None else None)
        ws.cell(i, 10, float(r["left"]) if r["left"] is not None else None)
        ws.cell(i, 11, r["flag"] or "正常")
        for j in range(1, len(head) + 1):
            ws.cell(i, j).border = S["box"]
        for j in (4, 5, 7, 9, 10):
            ws.cell(i, j).number_format = "#,##0.00"
        for j in (6, 8):
            ws.cell(i, j).number_format = "0.0%"
        if r["flag"]:
            for j in range(1, len(head) + 1):
                ws.cell(i, j).fill = S["red"] if "核销" in r["flag"] else S["yellow"]
    tot = 4 + len(res["exec"])
    ws.cell(tot, 1, "合计").font = Font(bold=True)
    ws.cell(tot, 4, float(res["tot_budget"])).number_format = "#,##0.00"
    ws.cell(tot, 5, float(res["tot_applied"])).number_format = "#,##0.00"
    ws.cell(tot, 6, float(res["use_rate"]) if res["use_rate"] is not None else None).number_format = "0.0%"
    ws.cell(tot, 7, float(res["tot_settled"])).number_format = "#,##0.00"
    ws.cell(tot, 8, float(res["exec_rate"]) if res["exec_rate"] is not None else None).number_format = "0.0%"
    ws.cell(tot, 9, float(q(res["tot_budget"] - res["tot_applied"]))).number_format = "#,##0.00"
    ws.cell(tot, 10, float(q(res["tot_budget"] - res["tot_settled"]))).number_format = "#,##0.00"
    for j in range(1, len(head) + 1):
        ws.cell(tot, j).font = Font(bold=True)
        ws.cell(tot, j).fill = S["green"]
        ws.cell(tot, j).border = S["box"]
    for j, w in enumerate([16, 18, 20, 14, 13, 11, 13, 11, 15, 15, 16], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C4"

    ws2 = wb.create_sheet("渠道汇总")
    head2 = ["渠道", "活动数", "预算金额", "已申请", "申请占用率", "已核销", "预算执行率",
             "余额（预算−核销）", "申请笔数", "核销笔数"]
    ws2.append(head2)
    for j, _ in enumerate(head2, 1):
        c = ws2.cell(1, j)
        c.font = S["bold"]
        c.fill = S["head"]
        c.alignment = S["center"]
        c.border = S["box"]
    for i, c in enumerate(res["chans"], 2):
        ws2.append([c["channel"], c["n_act"], float(c["budget"]), float(c["applied"]),
                    float(c["use_rate"]) if c["use_rate"] is not None else None,
                    float(c["settled"]),
                    float(c["exec_rate"]) if c["exec_rate"] is not None else None,
                    float(c["left"]), c["n_app"], c["n_rec"]])
        for j in range(1, len(head2) + 1):
            ws2.cell(i, j).border = S["box"]
        for j in (3, 4, 6, 8):
            ws2.cell(i, j).number_format = "#,##0.00"
        for j in (5, 7):
            ws2.cell(i, j).number_format = "0.0%"
    tot2 = 2 + len(res["chans"])
    ws2.cell(tot2, 1, "合计").font = Font(bold=True)
    ws2.cell(tot2, 3, float(res["tot_budget"])).number_format = "#,##0.00"
    ws2.cell(tot2, 4, float(res["tot_applied"])).number_format = "#,##0.00"
    ws2.cell(tot2, 5, float(res["use_rate"]) if res["use_rate"] is not None else None).number_format = "0.0%"
    ws2.cell(tot2, 6, float(res["tot_settled"])).number_format = "#,##0.00"
    ws2.cell(tot2, 7, float(res["exec_rate"]) if res["exec_rate"] is not None else None).number_format = "0.0%"
    ws2.cell(tot2, 8, float(q(res["tot_budget"] - res["tot_settled"]))).number_format = "#,##0.00"
    ws2.cell(tot2, 9, sum(c["n_app"] for c in res["chans"]))
    ws2.cell(tot2, 10, sum(c["n_rec"] for c in res["chans"]))
    for j in range(1, len(head2) + 1):
        ws2.cell(tot2, j).font = Font(bold=True)
        ws2.cell(tot2, j).fill = S["green"]
        ws2.cell(tot2, j).border = S["box"]
    for j, w in enumerate([16, 8, 14, 13, 11, 13, 11, 16, 9, 9], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    ws3 = wb.create_sheet("预算外")
    head3 = ["申请号", "渠道", "活动", "申请金额", "已核销", "说明"]
    ws3.append(head3)
    for j, _ in enumerate(head3, 1):
        c = ws3.cell(1, j)
        c.font = S["bold"]
        c.fill = S["head"]
        c.alignment = S["center"]
        c.border = S["box"]
    for i, a in enumerate(res["external"], 2):
        ws3.append([a["no"], a["channel"], a["activity"],
                    float(a["amount"]) if a["amount"] is not None else None,
                    float(a["settled"]),
                    "预算表里没有这个渠道 + 活动，不计入执行率"])
        for j in range(1, len(head3) + 1):
            ws3.cell(i, j).border = S["box"]
        ws3.cell(i, 4).number_format = "#,##0.00"
        ws3.cell(i, 5).number_format = "#,##0.00"
    if not res["external"]:
        ws3.cell(2, 1, "没有预算外的申请")
    for j, w in enumerate([14, 16, 18, 13, 13, 46], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w
    wb.save(str(out))


def build_app_xlsx(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Font
    from openpyxl.utils import get_column_letter
    S = _styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "申请明细"
    head = ["申请号", "渠道", "活动", "申请人", "申请日", "申请金额", "已核销", "未核销",
            "核销率", "核销笔数", "最近核销日", "状态", "距申请天数", "备注"]
    ws.append([f"费用申请核销明细（{len(res['apps'])} 张申请，申请 "
               f"{money(res['tot_applied'])} 元，已核销 {money(res['tot_settled'])} 元，"
               f"未核销 {money(res['tot_unsettled'])} 元）"])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append([meta["note"]])
    ws.append(head)
    for j, _ in enumerate(head, 1):
        c = ws.cell(3, j)
        c.font = S["bold"]
        c.fill = S["head"]
        c.alignment = S["center"]
        c.border = S["box"]
    for i, a in enumerate(res["apps"], 4):
        last = max((r["date"] for r in a["recs"] if r["date"] is not None), default=None)
        st = app_status(a)
        ws.cell(i, 1, a["no"])
        ws.cell(i, 2, a["channel"])
        ws.cell(i, 3, a["activity"])
        ws.cell(i, 4, a["applicant"])
        ws.cell(i, 5, fmt_d(a["date"]))
        ws.cell(i, 6, float(a["amount"]) if a["amount"] is not None else None)
        ws.cell(i, 7, float(a["settled"]))
        ws.cell(i, 8, float(a["unsettled"]) if a["amount"] is not None and a["amount"] > 0 else None)
        ws.cell(i, 9, float(a["rate"]) if a["rate"] is not None else None)
        ws.cell(i, 10, len(a["recs"]))
        ws.cell(i, 11, fmt_d(last))
        ws.cell(i, 12, st)
        ws.cell(i, 13, a["days"] if a["days"] is not None else "")
        ws.cell(i, 14, a["note"])
        for j in range(1, len(head) + 1):
            ws.cell(i, j).border = S["box"]
        for j in (6, 7, 8):
            ws.cell(i, j).number_format = "#,##0.00"
        ws.cell(i, 9).number_format = "0.0%"
        if st in ("超申请", "金额异常"):
            for j in range(1, len(head) + 1):
                ws.cell(i, j).fill = S["red"]
        elif st in ("未核销", "部分核销") and (a["days"] or 0) > res["stale"]:
            for j in range(1, len(head) + 1):
                ws.cell(i, j).fill = S["yellow"]
    tot = 4 + len(res["apps"])
    ws.cell(tot, 1, "合计").font = Font(bold=True)
    ws.cell(tot, 6, float(res["tot_applied"])).number_format = "#,##0.00"
    ws.cell(tot, 7, float(res["tot_settled"])).number_format = "#,##0.00"
    ws.cell(tot, 8, float(res["tot_unsettled"])).number_format = "#,##0.00"
    for j in range(1, len(head) + 1):
        ws.cell(tot, j).font = Font(bold=True)
        ws.cell(tot, j).fill = S["green"]
        ws.cell(tot, j).border = S["box"]
    for j, w in enumerate([14, 15, 17, 9, 12, 13, 13, 12, 9, 8, 12, 11, 10, 18], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "B4"

    ws2 = wb.create_sheet("核销流水")
    head2 = ["核销号", "申请号", "核销金额", "发票号", "核销日期", "对应渠道", "对应活动", "匹配情况"]
    ws2.append(head2)
    for j, _ in enumerate(head2, 1):
        c = ws2.cell(1, j)
        c.font = S["bold"]
        c.fill = S["head"]
        c.alignment = S["center"]
        c.border = S["box"]
    for i, r in enumerate(res["recs"], 2):
        a = r["match"]
        ws2.append([r["no"], r["app"],
                    float(r["amount"]) if r["amount"] is not None else None,
                    r["invoice"], fmt_d(r["date"]),
                    a["channel"] if a else "", a["activity"] if a else "",
                    "对上了" if a else "申请号找不到"])
        for j in range(1, len(head2) + 1):
            ws2.cell(i, j).border = S["box"]
        ws2.cell(i, 3).number_format = "#,##0.00"
        if not a:
            for j in range(1, len(head2) + 1):
                ws2.cell(i, j).fill = S["red"]
    tot2 = 2 + len(res["recs"])
    ws2.cell(tot2, 1, "合计").font = Font(bold=True)
    ws2.cell(tot2, 3, float(dsum(r["amount"] for r in res["recs"]
                                 if r["amount"] is not None))).number_format = "#,##0.00"
    for j in range(1, len(head2) + 1):
        ws2.cell(tot2, j).font = Font(bold=True)
        ws2.cell(tot2, j).fill = S["green"]
        ws2.cell(tot2, j).border = S["box"]
    for j, w in enumerate([14, 14, 13, 16, 12, 15, 17, 14], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    wb.save(str(out))


def build_issue_xlsx(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Font
    from openpyxl.utils import get_column_letter
    S = _styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "异常清单"
    head = ["级别", "类别", "对象", "问题", "涉及金额", "怎么改"]
    ws.append(head)
    for j, _ in enumerate(head, 1):
        c = ws.cell(1, j)
        c.font = S["bold"]
        c.fill = S["head"]
        c.alignment = S["center"]
        c.border = S["box"]
    for i, p in enumerate(res["problems"], 2):
        ws.append([p["lv"], p["cat"], p["who"], p["what"],
                   float(p["amount"]) if p["amount"] is not None else None, p["fix"]])
        fill = S["red"] if p["lv"] == "✘" else (S["yellow"] if p["lv"] == "⚠" else None)
        for j in range(1, len(head) + 1):
            ws.cell(i, j).border = S["box"]
            ws.cell(i, j).alignment = S["wrap"]
            if fill:
                ws.cell(i, j).fill = fill
        ws.cell(i, 5).number_format = "#,##0.00"
    for j, w in enumerate([6, 8, 24, 62, 13, 56], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("分类小结")
    ws2.append(["类别", "条数", "涉及金额", "说明"])
    for j in (1, 2, 3, 4):
        c = ws2.cell(1, j)
        c.font = S["bold"]
        c.fill = S["head"]
        c.border = S["box"]
    groups = {}
    for p in res["problems"]:
        k = (p["lv"], p["cat"])
        d = groups.setdefault(k, {"n": 0, "amt": Z})
        d["n"] += 1
        d["amt"] = q(d["amt"] + (p["amount"] or Z))
    tips = {
        ("✘", "预算"): "预算硬约束：要么追加预算，要么把申请和核销压下来",
        ("✘", "核销"): "核销数字对不上：多是重复核销或申请漏报追加",
        ("✘", "申请"): "申请金额不对，先改申请再核销",
        ("⚠", "预算"): "预算外或重复预算：补预算行或合并",
        ("⚠", "核销"): "超期未核销、发票重复：催发票、查重",
        ("⚠", "申请"): "申请缺日期、重号：补上",
        ("·", "核销"): "缺发票号：补上，方便查重",
    }
    lv_order = {"✘": 0, "⚠": 1, "·": 2}
    for k in sorted(groups, key=lambda x: (lv_order[x[0]], x[1])):
        d = groups[k]
        ws2.append([f"{k[0]} {k[1]}", d["n"], float(d["amt"]) if d["amt"] else None,
                    tips.get(k, "")])
    ws2.append(["合计", len(res["problems"]), None,
                "金额按类别分行列示，不做总计：同一笔钱可能同时出现在两条里"])
    for r in range(2, 3 + len(groups)):
        for j in (1, 2, 3, 4):
            ws2.cell(r, j).border = S["box"]
        ws2.cell(r, 3).number_format = "#,##0.00"
    for j, w in enumerate([14, 8, 14, 60], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    wb.save(str(out))


def print_summary(res):
    print("\n一、预算执行")
    rows = [[r["channel"], r["activity"], money(r["budget"]), money(r["applied"]),
             pct(r["use_rate"]), money(r["settled"]), pct(r["exec_rate"]),
             money(r["left"]), r["flag"] or "正常"] for r in res["exec"]]
    print_table(["渠道", "活动", "预算", "已申请", "占用率", "已核销", "执行率", "余额", "状态"], rows)
    print(f"  合计：预算 {money(res['tot_budget'])}　申请 {money(res['tot_applied'])}"
          f"（{pct(res['use_rate'])}）　核销 {money(res['tot_settled'])}（{pct(res['exec_rate'])}）")

    print("\n二、按渠道")
    rows = [[c["channel"], c["n_act"], money(c["budget"]), money(c["applied"]), pct(c["use_rate"]),
             money(c["settled"]), pct(c["exec_rate"]), money(c["left"])] for c in res["chans"]]
    print_table(["渠道", "活动数", "预算", "已申请", "占用率", "已核销", "执行率", "余额"], rows)

    print("\n三、申请核销")
    st = {}
    for a in res["apps"]:
        s = app_status(a)
        st[s] = st.get(s, 0) + 1
    print(f"  申请 {len(res['apps'])} 张：" + "、".join(f"{k} {v} 张" for k, v in st.items()))
    print(f"  未核销合计 {money(res['tot_unsettled'])} 元；超过 {res['stale']} 天没核销完的 "
          f"{sum(1 for p in res['problems'] if '天' in p['what'] and '还没核销完' in p['what'])} 张")
    if res["external"]:
        print(f"  预算外申请 {len(res['external'])} 张，金额 {money(res['ext_amt'])} 元")
    if res["orphan"]:
        print(f"  核销对不上申请的 {len(res['orphan'])} 笔，金额 {money(res['orphan_amt'])} 元")

    bad = [p for p in res["problems"] if p["lv"] == "✘"]
    warn = [p for p in res["problems"] if p["lv"] == "⚠"]
    info = [p for p in res["problems"] if p["lv"] == "·"]
    print(f"\n四、异常：✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
    for p in res["problems"][:10]:
        print(f"  {p['lv']} {p['who']}　{p['what']}")
    if len(res["problems"]) > 10:
        print(f"  （还有 {len(res['problems']) - 10} 条，见「异常清单」）")
    if not res["problems"]:
        print("  没发现问题。")


# ---------- 命令 ----------

def load_tables(a):
    files = [hk.need_file(x, ".xlsx", ".xlsm", ".csv") for x in a.files]
    sheets = []
    for f in files:
        for name, rows in open_book(f, None):
            sheets.append((f, name, rows))
    got = {}
    forced = {"budget": a.sheet_budget, "app": a.sheet_app, "rec": a.sheet_rec}
    for role, sname in forced.items():
        if not sname:
            continue
        hit = [s for s in sheets if s[1] == sname]
        if not hit:
            raise hk.UserError(f"没有叫「{sname}」的工作表；找到的有："
                               f"{'、'.join(n for _f, n, _r in sheets)}")
        f, name, rows = hit[0]
        hrow, cols, _ = find_header(rows, role)
        if hrow is None:
            raise hk.UserError(f"「{name}」不像{'预算表' if role == 'budget' else ('费用申请' if role == 'app' else '核销记录')}："
                               f"表头里要有{('渠道、活动、预算金额' if role == 'budget' else ('申请号、渠道、活动、申请金额' if role == 'app' else '核销号、申请号、核销金额'))}")
        got[role] = (f, name, rows, hrow, cols)

    cands = []
    for idx, (f, name, rows) in enumerate(sheets):
        for role in ("budget", "app", "rec"):
            hrow, cols, _ = find_header(rows, role)
            if hrow is None:
                continue
            sc = score_role(role, cols)
            if sc > 0:
                cands.append((sc, idx, role, hrow, cols))
    cands.sort(key=lambda x: -x[0])
    used_sheets, used_roles = set(), set()
    for sc, idx, role, hrow, cols in cands:
        if role in got or role in used_roles or idx in used_sheets:
            continue
        f, name, rows = sheets[idx]
        got[role] = (f, name, rows, hrow, cols)
        used_roles.add(role)
        used_sheets.add(idx)
    missing = [r for r in ("budget", "app", "rec") if r not in got]
    if missing:
        names = {"budget": "预算表（渠道、活动、预算金额）",
                 "app": "费用申请（申请号、渠道、活动、申请金额）",
                 "rec": "核销记录（核销号、申请号、核销金额）"}
        raise hk.UserError("没认出" + "、".join(names[r] for r in missing)
                           + "；表头放在前几行、别合并单元格，或者用 --sheet-budget / "
                             "--sheet-app / --sheet-rec 指定工作表")
    return got


def cmd_recon(a):
    got = load_tables(a)
    bf, bname, brows, bhrow, bcols = got["budget"]
    af, aname, arows, ahrow, acols = got["app"]
    rf, rname, rrows, rhrow, rcols = got["rec"]
    budgets = parse_budgets(brows, bhrow, bcols)
    apps = parse_apps(arows, ahrow, acols)
    recs = parse_recs(rrows, rhrow, rcols)
    if not budgets:
        raise hk.UserError("预算表里没有数据行")
    if not apps:
        raise hk.UserError("费用申请里没有数据行")
    today = parse_date(a.today) or date.today()
    stale = int(a.stale_days)
    if stale <= 0:
        raise hk.UserError("--stale-days 要大于 0")
    res = recon(budgets, apps, recs, today, stale)

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    meta = {"note": (f"数据来源：预算表「{bf.name}/{bname}」、费用申请「{af.name}/{aname}」、"
                     f"核销记录「{rf.name}/{rname}」；按 {today.isoformat()} 算，"
                     f"超过 {stale} 天没核销完的提醒。预算以财务核定为准。")}
    p1 = hk.new_path(out_dir / "预算执行表.xlsx")
    p2 = hk.new_path(out_dir / "申请核销明细.xlsx")
    p3 = hk.new_path(out_dir / "异常清单.xlsx")
    build_budget_xlsx(p1, res, meta)
    build_app_xlsx(p2, res, meta)
    build_issue_xlsx(p3, res, meta)

    print(f"读表：{bf.name}（预算表「{bname}」）、{af.name}（费用申请「{aname}」）、"
          f"{rf.name}（核销记录「{rname}」）")
    print(f"预算 {len(budgets)} 行、申请 {len(apps)} 条、核销 {len(recs)} 条")
    print_summary(res)
    print("\n已生成：")
    print(f"  {p1}")
    print("    渠道活动执行（预算、已申请、占用率、已核销、执行率、余额）、渠道汇总、预算外")
    print(f"  {p2}")
    print("    申请明细（已核销、未核销、核销率、状态）+ 核销流水（匹配情况）")
    print(f"  {p3}")
    print("    异常清单（每条写清对象、金额、怎么改）+ 分类小结")
    print(f"\n核销率 = 该申请的已核销 ÷ 申请金额；预算执行率 = 该渠道活动的已核销 ÷ 预算。"
          f"同名文件不覆盖，会自动加 _2。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    today = parse_date(a.today) or date.today()

    def d(n):
        return (today + timedelta(days=int(n))).isoformat()

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "渠道费用核销.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "渠道费用核销.xlsx"
    out = hk.new_path(out)

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    wb = Workbook()

    ws = wb.active
    ws.title = "预算表"
    ws["A1"] = "渠道预算（示例，渠道、活动、金额都是编的）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["渠道", "活动", "预算金额", "期间", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    budgets = [
        ("电商平台", "平台大促", 200000, (-60, 5), ""),
        ("电商平台", "日常推广", 120000, (-110, -70), ""),
        ("线下门店", "新店开业", 80000, (-120, -85), ""),
        ("线下门店", "社区地推", 50000, (-70, 10), ""),
        ("社交媒体", "达人合作", 150000, (-90, -30), ""),
        ("社交媒体", "信息流投放", 90000, (-45, 15), ""),
        ("行业展会", "大型展会", 60000, (-160, -125), ""),
        ("行业展会", "区域展会", 100000, (-70, -20), ""),
    ]
    for i, (ch, act, amt, (s, e), note) in enumerate(budgets, 4):
        ws.cell(i, 1, ch)
        ws.cell(i, 2, act)
        c = ws.cell(i, 3, amt)
        c.number_format = "#,##0.00"
        ws.cell(i, 4, f"{d(s)} ~ {d(e)}")
        ws.cell(i, 5, note)
    for j, w in enumerate([14, 16, 13, 26, 10], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("费用申请")
    ws2["A1"] = "费用申请（申请号、渠道、活动、申请金额、申请日、申请人）"
    ws2["A1"].font = Font(bold=True, size=12)
    head2 = ["申请号", "渠道", "活动", "申请金额", "申请日", "申请人", "备注"]
    for j, h in enumerate(head2, 1):
        c = ws2.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    apps = [
        ("SQ-2026-001", "电商平台", "平台大促", 70000, -45, "张伟", ""),
        ("SQ-2026-002", "电商平台", "平台大促", 60000, -40, "李娜", ""),
        ("SQ-2026-003", "电商平台", "平台大促", 55000, -30, "张伟", ""),
        ("SQ-2026-004", "电商平台", "日常推广", 50000, -100, "李娜", ""),
        ("SQ-2026-005", "电商平台", "日常推广", 45000, -95, "张伟", ""),
        ("SQ-2026-006", "线下门店", "新店开业", 30000, -110, "王强", ""),
        ("SQ-2026-007", "线下门店", "新店开业", 25000, -105, "赵敏", ""),
        ("SQ-2026-008", "线下门店", "新店开业", 20000, -90, "赵敏", "一直没核销"),
        ("SQ-2026-009", "线下门店", "社区地推", 22000, -60, "王强", ""),
        ("SQ-2026-010", "线下门店", "社区地推", 24000, -55, "赵敏", ""),
        ("SQ-2026-011", "社交媒体", "达人合作", 60000, -75, "李娜", ""),
        ("SQ-2026-012", "社交媒体", "达人合作", 50000, -65, "刘洋", ""),
        ("SQ-2026-013", "社交媒体", "达人合作", 50000, -50, "刘洋", ""),
        ("SQ-2026-014", "社交媒体", "信息流投放", 45000, -35, "刘洋", ""),
        ("SQ-2026-015", "社交媒体", "信息流投放", 40000, -25, "李娜", ""),
        ("SQ-2026-016", "行业展会", "大型展会", 30000, -150, "周敏", ""),
        ("SQ-2026-017", "行业展会", "大型展会", 28000, -140, "周敏", "一直没核销"),
        ("SQ-2026-018", "行业展会", "区域展会", 35000, -55, "周敏", ""),
        ("SQ-2026-019", "行业展会", "区域展会", 30000, -40, "刘洋", ""),
        ("SQ-2026-020", "行业展会", "海外展会", -32000, -15, "周敏", "活动不在预算表，金额还是负数"),
    ]
    for i, (no, ch, act, amt, off, who, note) in enumerate(apps, 4):
        ws2.cell(i, 1, no)
        ws2.cell(i, 2, ch)
        ws2.cell(i, 3, act)
        c = ws2.cell(i, 4, amt)
        c.number_format = "#,##0.00"
        ws2.cell(i, 5, d(off))
        ws2.cell(i, 6, who)
        ws2.cell(i, 7, note)
    for j, w in enumerate([15, 14, 16, 13, 12, 9, 30], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    ws3 = wb.create_sheet("核销记录")
    ws3["A1"] = "核销记录（核销号、申请号、核销金额、发票号、核销日期）"
    ws3["A1"].font = Font(bold=True, size=12)
    head3 = ["核销号", "申请号", "核销金额", "发票号", "核销日期", "备注"]
    for j, h in enumerate(head3, 1):
        c = ws3.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    recs = [
        ("HX-2026-001", "SQ-2026-016", 20000, "FP-2026-0301", -140, ""),
        ("HX-2026-002", "SQ-2026-016", 10000, "FP-2026-0302", -135, ""),
        ("HX-2026-003", "SQ-2026-006", 30000, "FP-2026-0701", -95, ""),
        ("HX-2026-004", "SQ-2026-007", 25000, "FP-2026-0702", -90, ""),
        ("HX-2026-005", "SQ-2026-004", 50000, "FP-2026-0601", -85, ""),
        ("HX-2026-006", "SQ-2026-005", 30000, "FP-2026-0602", -82, ""),
        ("HX-2026-007", "SQ-2026-005", 15000, "FP-2026-0603", -80, ""),
        ("HX-2026-008", "SQ-2026-011", 60000, "FP-2026-0801", -60, ""),
        ("HX-2026-009", "SQ-2026-012", 30000, "FP-2026-0802", -55, ""),
        ("HX-2026-010", "SQ-2026-012", 20000, "FP-2026-0803", -50, ""),
        ("HX-2026-011", "SQ-2026-009", 22000, "FP-2026-0901", -50, ""),
        ("HX-2026-012", "SQ-2026-010", 12000, "FP-2026-0902", -45, ""),
        ("HX-2026-013", "SQ-2026-018", 35000, "FP-2026-0904", -40, ""),
        ("HX-2026-014", "SQ-2026-013", 45000, "FP-2026-0903", -35, ""),
        ("HX-2026-015", "SQ-2026-001", 70000, "FP-2026-1001", -30, ""),
        ("HX-2026-016", "SQ-2026-014", 30000, "FP-2026-1005", -30, "同一张发票分两次核销"),
        ("HX-2026-017", "SQ-2026-002", 60000, "FP-2026-1002", -25, ""),
        ("HX-2026-018", "SQ-2026-019", 30000, "FP-2026-0905", -25, ""),
        ("HX-2026-019", "SQ-2026-003", 40000, "FP-2026-1003", -20, ""),
        ("HX-2026-020", "SQ-2026-014", 15000, "FP-2026-1005", -20, "同一张发票分两次核销"),
        ("HX-2026-021", "SQ-2026-010", 12000, "FP-2026-0906", -12, ""),
        ("HX-2026-022", "SQ-2026-003", 20000, "FP-2026-1004", -10, "SQ-2026-003 核销合计超出申请"),
        ("HX-2026-023", "SQ-2026-015", 38000, "FP-2026-1006", -10, ""),
        ("HX-2026-024", "SQ-2026-099", 12000, "FP-2026-1008", -8, "申请号写错，对不上"),
        ("HX-2026-025", "SQ-2026-015", 2000, "FP-2026-1007", -2, ""),
    ]
    for i, (no, app, amt, inv, off, note) in enumerate(recs, 4):
        ws3.cell(i, 1, no)
        ws3.cell(i, 2, app)
        c = ws3.cell(i, 3, amt)
        c.number_format = "#,##0.00"
        ws3.cell(i, 4, inv)
        ws3.cell(i, 5, d(off))
        ws3.cell(i, 6, note)
    for j, w in enumerate([15, 15, 13, 16, 12, 32], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w

    ws4 = wb.create_sheet("问题说明")
    ws4["A1"] = "这 20 张申请、25 笔核销里故意留了这些情形（示例日期按运行当天往前推，活动名只是示意）"
    ws4["A1"].font = Font(bold=True, size=12)
    notes = [
        ("达人合作申请超预算", "3 张申请合计 160,000 元，预算 150,000 元，申请占用率 106.7%"),
        ("达人合作核销超预算", "核销合计 155,000 元，预算 150,000 元，执行率 103.3%"),
        ("核销超申请", "SQ-2026-003 申请 55,000，核销 40,000 + 20,000 = 60,000，多 5,000"),
        ("申请 60 天未核销", "SQ-2026-008（90 天）、SQ-2026-017（140 天）一分钱没核销"),
        ("发票号重复", "FP-2026-1005 在 HX-2026-016 和 HX-2026-020 各出现一次"),
        ("核销申请号对不上", "HX-2026-024 写的是 SQ-2026-099，申请表里没有"),
        ("渠道活动不在预算表", "SQ-2026-020 是「行业展会 / 冬季展会」，预算表没有这一行"),
        ("申请金额为负", "SQ-2026-020 金额 −32,000，不计入申请合计"),
    ]
    ws4.append([])
    ws4.append(["情形", "在哪"])
    ws4.cell(3, 1).font = Font(bold=True)
    ws4.cell(3, 2).font = Font(bold=True)
    for i, (k, v) in enumerate(notes, 4):
        ws4.cell(i, 1, k)
        ws4.cell(i, 2, v)
    ws4.column_dimensions["A"].width = 26
    ws4.column_dimensions["B"].width = 72

    wb.save(str(out))
    print(f"已存：{out}（四张表：预算表 8 行、费用申请 20 张、核销记录 25 笔、问题说明）")
    print("手算对照：达人合作申请 60,000 + 50,000 + 50,000 = 160,000 > 预算 150,000；"
          "核销 155,000 ÷ 150,000 = 103.3%；SQ-2026-003 核销 60,000 > 申请 55,000。")
    print("跑完 recon 应该看到：预算 850,000、申请 769,000（90.5%）、核销 721,000（84.8%）、"
          "未核销 53,000。")
    print("\n接着跑：recon 渠道费用核销.xlsx　　check（内置例子自检）")
    return 0


def cmd_check(a):
    print("内置例子自检（渠道费用核销）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    today = date(2026, 12, 6)

    def B(ch, act, amt, period="2026-01-01 ~ 2026-12-31", row=0):
        return {"row": row, "channel": ch, "activity": act,
                "budget": q(Decimal(str(amt))) if amt is not None else None,
                "period": period, "note": ""}

    def A(no, ch, act, amt, off, row=0):
        return {"row": row, "no": no, "channel": ch, "activity": act,
                "amount": q(Decimal(str(amt))) if amt is not None else None,
                "date": today + timedelta(days=off), "applicant": "张伟", "note": ""}

    def R(no, app, amt, inv, off, row=0):
        return {"row": row, "no": no, "app": app,
                "amount": q(Decimal(str(amt))) if amt is not None else None,
                "invoice": inv, "date": today + timedelta(days=off), "note": ""}

    budgets = [B("渠道A", "活动1", 90000)]
    apps = [
        A("SQ-001", "渠道A", "活动1", 60000, -100),
        A("SQ-002", "渠道A", "活动1", 50000, -10),
        A("SQ-003", "渠道A", "活动1", 40000, -90),
        A("SQ-004", "渠道B", "活动9", 30000, -5),   # 预算外
    ]
    recs = [
        R("HX-001", "SQ-001", 70000, "FP-1", -50),   # 核销超申请
        R("HX-002", "SQ-002", 10000, "FP-2", -5),
        R("HX-003", "SQ-003", 20000, "FP-1", -40),   # 发票号与 HX-001 重复
        R("HX-004", "SQ-999", 8000, "FP-3", -3),     # 申请号对不上
    ]
    r = recon(budgets, apps, recs, today, 60)

    print("\n例子 1：预算 90,000，申请 60,000 + 50,000 + 40,000 = 150,000")
    ok(r["tot_applied"] == Decimal("150000.00"),
       f"申请合计 {money(r['tot_applied'])}（应 150,000.00）")
    ok(r["use_rate"] == Decimal("1.6667"),
       f"申请占用率 = 150,000 ÷ 90,000 = {pct(r['use_rate'])}（应 166.7%）")
    ok(any("超过预算 90,000.00" in p["what"] and p["lv"] == "✘" for p in r["problems"]),
       "申请合计超预算 → 报 ✘")

    print("\n例子 2：核销 70,000 + 10,000 + 20,000 = 100,000（另 8,000 对不上申请）")
    ok(r["tot_settled"] == Decimal("100000.00"),
       f"核销合计 {money(r['tot_settled'])}（8,000 那笔申请号对不上，不计入）")
    ok(r["exec_rate"] == Decimal("1.1111"),
       f"预算执行率 = 100,000 ÷ 90,000 = {pct(r['exec_rate'])}（应 111.1%）")
    ok(r["orphan_amt"] == Decimal("8000.00") and len(r["orphan"]) == 1,
       f"核销申请号对不上 1 笔、{money(r['orphan_amt'])} 元")

    print("\n例子 3：每张申请的核销率和状态")
    by = {a["no"]: a for a in r["apps"]}
    ok(by["SQ-001"]["settled"] == Decimal("70000.00") and app_status(by["SQ-001"]) == "超申请",
       f"SQ-001 申请 60,000、核销 70,000 → 超申请，核销率 {pct(by['SQ-001']['rate'])}")
    ok(by["SQ-002"]["unsettled"] == Decimal("40000.00") and app_status(by["SQ-002"]) == "部分核销",
       "SQ-002 申请 50,000、核销 10,000 → 部分核销，未核销 40,000")
    ok(by["SQ-003"]["settled"] == Decimal("20000.00") and app_status(by["SQ-003"]) == "部分核销",
       "SQ-003 申请 40,000、核销 20,000 → 部分核销")
    ok(any("超过申请 60,000.00" in p["what"] for p in r["problems"]),
       "SQ-001 核销 70,000 > 申请 60,000 → 报 ✘ 核销超申请")

    print("\n例子 4：申请 60 天没核销完（SQ-003 申请日 90 天前，还剩 20,000）")
    ok(any("还没核销完" in p["what"] and "90 天" in p["what"] for p in r["problems"]),
       "SQ-003 已 90 天、还剩 20,000 → 报 ⚠")
    ok(not any("还没核销完" in p["what"] and "SQ-002" in p["who"] for p in r["problems"]),
       "SQ-002 申请 10 天，不报超期")
    r2 = recon(budgets, apps, recs, today, 200)
    ok(not any("还没核销完" in p["what"] for p in r2["problems"]),
       "--stale-days 200 时不再报超期（天数可配）")

    print("\n例子 5：发票号重复、预算外申请")
    ok(any("FP-1" in p["who"] and p["lv"] == "⚠" for p in r["problems"]),
       "FP-1 出现在两笔核销里 → 报 ⚠")
    ok(len(r["external"]) == 1 and r["external"][0]["no"] == "SQ-004",
       "SQ-004 渠道B / 活动9 不在预算表 → 归入预算外")
    ok(any("不在预算表" in p["what"] for p in r["problems"]), "预算外申请 → 报 ⚠")

    print("\n例子 6：超预算、余额、按渠道汇总")
    row = r["exec"][0]
    ok(row["budget"] == Decimal("90000.00") and row["left"] == Decimal("-10000.00"),
       f"余额 = 预算 − 核销 = 90,000 − 100,000 = {money(row['left'])}（负数是超支）")
    ok(row["free_by_apply"] == Decimal("-60000.00"),
       f"可用 = 预算 − 申请 = 90,000 − 150,000 = {money(row['free_by_apply'])}")
    ok(len(r["chans"]) == 1 and r["chans"][0]["channel"] == "渠道A",
       "按渠道汇总：渠道A 1 个活动、3 张申请")

    print("\n例子 7：申请金额为负")
    r3 = recon(budgets, [A("SQ-N", "渠道A", "活动1", -1000, -3)], [], today, 60)
    ok(any("不是正数" in p["what"] for p in r3["problems"]),
       "申请金额 −1,000 → 报 ✘")
    ok(r3["tot_applied"] == Decimal("0.00"), "负数不计入申请合计")

    print("\n例子 8：金额精度（Decimal，四舍五入到分）")
    r4 = recon([B("渠道A", "活动1", 3)], [A("SQ-1", "渠道A", "活动1", 1, -1),
                                          A("SQ-2", "渠道A", "活动1", 2, -1)], [], today, 60)
    ok(r4["tot_applied"] == Decimal("3.00"), "1 + 2 = 3.00（用 Decimal，不出现浮点误差）")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：申请合计、预算执行率、占用率、核销率、超预算、核销超申请、60 天未核销、"
          "发票重复、申请号对不上、预算外、申请金额为负、余额和精度都对。")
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
    p = argparse.ArgumentParser(prog="channel_spend.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("recon", help="出预算执行表、申请核销明细、异常清单三份 Excel")
    c.add_argument("files", nargs="+", help="预算/申请/核销文件（xlsx/csv，可以一个文件三张表）")
    c.add_argument("--sheet-budget", help="预算表在第几张工作表")
    c.add_argument("--sheet-app", help="费用申请在第几张工作表")
    c.add_argument("--sheet-rec", help="核销记录在第几张工作表")
    c.add_argument("--stale-days", type=int, default=STALE_DAYS,
                   help=f"申请多少天没核销完要提醒，默认 {STALE_DAYS}")
    c.add_argument("--today", help="按哪天算挂账天数（默认今天）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    s.add_parser("check", help="内置小例子自检：执行率、占用率、核销率、超预算、超期算得对不对")

    c = s.add_parser("sample", help="造示例：4 渠道 8 活动、20 张申请、25 笔核销")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    c.add_argument("--today", help="示例日期按哪天往前排（默认今天）")
    return hk.run(p, {"recon": cmd_recon, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
