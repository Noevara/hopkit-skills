"""企业保险台账：读保单清单（保单号、险种、标的、保额、免赔额、保费、起止日、保险公司、经纪人），
算剩余天数和到期分档，按险种和标的汇总保额与保费，按资产价值算保额覆盖率和缺口，标保额不足、
重复投保、到期未续、数据不完整；出保险台账 Excel、到期提醒日历和缺口清单。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import hashlib
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("台账只按保单上的保额、保费和日期算：保额够不够要结合资产实际价值、免赔额和条款看，"
            "理赔能不能赔、赔多少以保险公司核赔结论为准。")

WARN_DAYS = 30        # 30 天内到期
FAR_DAYS = 90         # 90 天内到期
REMIND_DAYS = (30, 7, 1)


# ---------- 表头 ----------

POLICY_ALIASES = {
    "no": ("保单号", "保单编号", "保险单号", "单号", "保单编码"),
    "kind": ("险种", "保险险种", "保险类型", "险别", "险种名称", "投保险种"),
    "target": ("标的", "保险标的", "标的名称", "投保标的", "标的物", "保障对象", "承保标的"),
    "insured": ("保额", "保险金额", "责任限额", "赔偿限额", "每次事故限额", "累计赔偿限额"),
    "deductible": ("免赔额", "免赔", "绝对免赔额", "每次事故免赔额"),
    "premium": ("保费", "保险费", "年保费", "应交保费", "实交保费"),
    "start": ("起保日", "起保日期", "保险起期", "生效日", "起始日", "保险期间起", "保单起期",
              "承保起期"),
    "end": ("终保日", "终保日期", "到期日", "保险止期", "终止日", "保险期间止", "保单止期",
            "承保止期", "到期日期"),
    "company": ("保险公司", "保险人", "承保公司", "承保人"),
    "broker": ("经纪人", "保险经纪人", "经纪公司", "代理", "渠道"),
    "status": ("状态", "保单状态", "续保状态", "是否续保"),
    "staff": ("员工人数", "参保人数", "职工人数", "在册人数", "人数"),
    "note": ("备注", "说明", "特别约定"),
}

POLICY_ORDER = ["no", "kind", "target", "insured", "deductible", "premium", "start", "end",
                "company", "broker", "status", "staff", "note"]

POLICY_NAME = {
    "no": "保单号", "kind": "险种", "target": "保险标的", "insured": "保额",
    "deductible": "免赔额", "premium": "保费", "start": "起保日", "end": "终保日",
    "company": "保险公司", "broker": "经纪人", "status": "状态", "staff": "员工人数",
    "note": "备注",
}

ASSET_ALIASES = {
    "target": ("标的", "保险标的", "资产名称", "资产内容", "名称", "固定资产", "资产类别",
               "项目", "厂房", "资产"),
    "value": ("资产价值", "账面价值", "账面原值", "资产原值", "资产净值", "金额", "价值",
              "购置原值", "重置价值", "资产金额"),
}
ASSET_ORDER = ["target", "value"]
ASSET_NAME = {"target": "标的", "value": "资产价值"}

CLAIM_ALIASES = {
    "date": ("日期", "出险日期", "理赔日期", "报案日期", "赔付日期"),
    "no": ("保单号", "保单编号", "保险单号", "单号", "关联保单"),
    "amount": ("赔付金额", "赔偿金额", "理赔金额", "已决金额", "金额", "赔款"),
    "status": ("状态", "理赔状态", "处理状态", "结案状态"),
    "note": ("备注", "说明", "出险原因", "事故说明"),
}
CLAIM_ORDER = ["date", "no", "amount", "status", "note"]
CLAIM_NAME = {"date": "日期", "no": "保单号", "amount": "赔付金额", "status": "状态",
              "note": "备注"}

KINDS = [
    ("财产", ("财产一切险", "财产综合险", "财产保险", "财产险", "财产", "厂房", "设备", "存货",
              "固定资产", "机损", "机器损坏", "营业中断")),
    ("雇主责任", ("雇主责任", "雇主")),
    ("公众责任", ("公众责任", "公众", "第三者责任", "场所责任", "产品责任")),
    ("货运", ("货运", "货物运输", "运输险", "物流责任", "货运险")),
    ("车辆", ("车辆", "车险", "交强险", "商业车险", "机动车辆", "车损")),
    ("责任", ("责任险", "职业责任", "董事责任", "董责")),
]
KIND_LABEL = ["财产", "雇主责任", "公众责任", "货运", "车辆", "责任", "其他"]

STATUS_VOID = ("退保", "已退保", "退保中", "作废", "已作废", "注销")
STATUS_VALID = ("有效", "在保", "正常", "承保中", "已生效")
STATUS_WAIT = ("待生效", "未生效", "待承保")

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


def score_policy(cols):
    return len(cols) + (4 if "no" in cols else 0) + (4 if "end" in cols else 0) \
        + (3 if "kind" in cols else 0) + (2 if "insured" in cols else 0) \
        + (2 if "premium" in cols else 0)


def score_asset(cols):
    return (4 if "target" in cols else 0) + (4 if "value" in cols else 0) + len(cols)


def score_claim(cols):
    return (4 if "no" in cols else 0) + (3 if "amount" in cols else 0) + len(cols)


def find_header(rows, aliases, order, scorer):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, aliases, order)
        sc = scorer(cols)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2]


def open_book(f, sheet=None):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet；Excel 才需要指定表名")
        text = hk.read_text(f)
        head = text[:4000]
        delim = "\t" if head.count("\t") > head.count(",") else ","
        import csv
        import io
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
                out.append((name, rows[:30000]))
        if not out:
            raise hk.UserError("这个 Excel 是空的")
        return out
    finally:
        wb.close()


# ---------- 日期和数字 ----------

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
    s = str(v).strip()
    m = DATE_RE.search(s)
    if not m:
        return None
    try:
        if m.group("y4"):
            return date(int(m.group("y4")), int(m.group("m4")), int(m.group("d4")))
        if m.group("y8"):
            return date(int(m.group("y8")), int(m.group("m8")), int(m.group("d8")))
    except ValueError:
        return None
    return None


def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "")
    s = s.replace("（", "(").replace("）", ")").replace(" ", "").replace("　", "")
    s = s.replace("￥", "").replace("¥", "").replace("元", "").replace("%", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--", "待定"):
        return None
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)\s*(万|千|亿)?", s)
    if not m:
        return None
    x = float(m.group(1)) * {"万": 1e4, "千": 1e3, "亿": 1e8}.get(m.group(2) or "", 1)
    return -x if neg else x


def n2(x, nd=2):
    if x is None:
        return "—"
    s = f"{x:,.{nd}f}"
    if "." in s:
        s = s.rstrip("0").rstrip(".")
    return s


def money(x):
    return "—" if x is None else f"{x:,.0f}"


def wan(x, nd=1):
    if x is None:
        return "—"
    return f"{x / 1e4:,.{nd}f} 万"


def pct(x, nd=1):
    return "—" if x is None else f"{x * 100:.{nd}f}%"


def fmt_d(d):
    return "" if d is None else d.isoformat()


def kind_of(v):
    t = norm(v)
    if not t:
        return ""
    for label, keys in KINDS:
        if any(k.lower() in t for k in keys):
            return label
    return "其他"


def status_kind(v):
    t = norm(v)
    if not t:
        return ""
    if any(k in t for k in STATUS_VOID):
        return "void"
    if any(k in t for k in STATUS_WAIT):
        return "wait"
    if any(k in t for k in STATUS_VALID):
        return "valid"
    return "?"


# ---------- 解析 ----------

def parse_policies(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        no = str(g("no") or "").strip()
        if no in ("合计", "小计", "总计") or no.startswith("合计"):
            continue
        rec = {"row": i + 1, "bad": [], "no": no}
        rec["kind_raw"] = str(g("kind") or "").strip()
        rec["kind_c"] = kind_of(rec["kind_raw"])
        rec["target"] = str(g("target") or "").strip()
        rec["company"] = str(g("company") or "").strip()
        rec["broker"] = str(g("broker") or "").strip()
        rec["note"] = str(g("note") or "").strip()
        rec["status_raw"] = str(g("status") or "").strip()
        rec["status_k"] = status_kind(rec["status_raw"])
        rec["staff"] = to_num(g("staff"))
        for role, label in (("start", "起保日"), ("end", "终保日")):
            v = g(role)
            rec[role] = parse_date(v)
            raw = str(v if v is not None else "").strip()
            if raw and rec[role] is None:
                rec["bad"].append((role, raw))
        for role in ("insured", "deductible", "premium"):
            v = g(role)
            rec[role] = to_num(v)
            raw = str(v if v is not None else "").strip()
            if raw and rec[role] is None:
                rec["bad"].append((role, raw))
        rec["claims"] = 0.0
        rec["claim_n"] = 0
        out.append(rec)
    return out


def parse_assets(rows, hrow, cols):
    out = {}
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        t = str(g("target") or "").strip()
        v = to_num(g("value"))
        if not t or v is None or t in ("合计", "小计", "总计"):
            continue
        out[norm(t)] = {"target": t, "value": v, "row": i + 1}
    return out


def parse_claims(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        no = str(g("no") or "").strip()
        amt = to_num(g("amount"))
        if not no and amt is None and not any(str(v or "").strip() for v in row):
            continue
        out.append({"row": i + 1, "date": parse_date(g("date")), "no": no,
                    "amount": amt, "status": str(g("status") or "").strip(),
                    "note": str(g("note") or "").strip()})
    return out


# ---------- 计算 ----------

def days_left(end, today):
    return None if end is None else (end - today).days


def bucket(d):
    if d is None:
        return "数据不完整"
    if d < 0:
        return "已过期"
    if d == 0:
        return "今天到期"
    if d <= WARN_DAYS:
        return "30 天内到期"
    if d <= FAR_DAYS:
        return "90 天内到期"
    return "正常"


def key_of(p):
    return (norm(p["target"]), p["kind_c"])


def is_active(p, today):
    if p["status_k"] == "void":
        return False
    if p["start"] is None or p["end"] is None:
        return False
    return p["start"] <= today <= p["end"]


def renewed(p, policies, today):
    if p["end"] is None:
        return False
    for q in policies:
        if q is p or q["status_k"] == "void":
            continue
        if key_of(q) != key_of(p):
            continue
        if q["start"] is not None and q["start"] > p["end"]:
            return True
        if is_active(q, today):
            return True
    return False


def enrich(p, today, policies):
    d = dict(p)
    d["left"] = days_left(p["end"], today)
    d["bucket"] = bucket(d["left"])
    d["active"] = is_active(p, today)
    d["flags"] = []
    if p["start"] is None or p["end"] is None:
        d["flags"].append("数据不完整")
    if d["bucket"] == "已过期":
        if p["status_k"] == "void":
            d["flags"].append("已退保")
        elif renewed(p, policies, today):
            d["flags"].append("已续保")
        else:
            d["flags"].append("到期未续")
    elif d["bucket"] == "今天到期":
        d["flags"].append("今天到期")
    elif d["bucket"] in ("30 天内到期", "90 天内到期"):
        d["flags"].append(d["bucket"])
    if p["kind_c"] == "其他" and p["kind_raw"]:
        d["flags"].append("险种认不出")
    if p["insured"] is None:
        d["flags"].append("缺保额")
    return d


def dup_groups(items, today):
    g = {}
    for p in items:
        if is_active(p, today) and p["target"]:
            g.setdefault(key_of(p), []).append(p)
    return {k: v for k, v in g.items() if len(v) > 1}


def coverage(items, assets, today, threshold):
    """按标的算财产险保额覆盖率：保额合计 ÷ 资产价值，缺口 = 资产价值 − 保额合计"""
    rows = {}
    for k, a in assets.items():
        rows[k] = {"key": k, "target": a["target"], "asset": a["value"],
                   "insured": 0.0, "n": 0, "n_active": 0, "policies": []}
    for p in items:
        if p["kind_c"] != "财产" or not p["target"]:
            continue
        k = norm(p["target"])
        r = rows.setdefault(k, {"key": k, "target": p["target"], "asset": None,
                                "insured": 0.0, "n": 0, "n_active": 0, "policies": []})
        r["n"] += 1
        r["policies"].append(p)
        if is_active(p, today):
            r["n_active"] += 1
            if p["insured"] is not None:
                r["insured"] += p["insured"]
    out = []
    for r in rows.values():
        if r["asset"] is None:
            r["rate"] = None
            r["gap"] = None
            r["short"] = False
            r["flags"] = ["没有资产价值，覆盖率算不出来"] if r["asset"] is None else []
            if r["n"] == 0:
                continue
        else:
            r["rate"] = (r["insured"] / r["asset"]) if r["asset"] else None
            r["gap"] = max(r["asset"] - r["insured"], 0.0)
            r["short"] = (r["rate"] is not None and r["rate"] < threshold)
            r["flags"] = []
            if r["short"]:
                r["flags"].append(f"保额不足（覆盖 {pct(r['rate'])} < {pct(threshold, 0)}）")
            if r["n"] == 0:
                r["flags"].append("没有保单")
            elif r["n_active"] == 0:
                r["flags"].append("没有有效保单（不在保期或缺起保日）")
            elif r["insured"] == 0:
                r["flags"].append("有效保单缺保额")
        out.append(r)
    out.sort(key=lambda r: (-(r["gap"] or 0), r["target"]))
    return out


def headcount(items, staff_opt):
    """雇主责任险的人均保额：优先用保单上的员工人数，没有就用 --staff"""
    n = staff_opt
    if n is None:
        for p in items:
            if p["kind_c"] == "雇主责任" and p["staff"]:
                n = p["staff"]
                break
    total = sum(p["insured"] or 0 for p in items
                if p["kind_c"] == "雇主责任" and p["insured"] is not None)
    per = (total / n) if n else None
    return n, total, per


# ---------- 检查 ----------

def validate(items, assets, today, cover, per_head, staff=None):
    prob = []

    def add(lv, p, what, fix):
        prob.append((lv, p["no"] or "（没写保单号）", p["row"], what, fix))

    seen = {}
    for p in items:
        if p["no"]:
            seen.setdefault(p["no"], []).append(p)

    for p in items:
        for role, raw in p["bad"]:
            label = {"start": "起保日", "end": "终保日", "insured": "保额",
                     "deductible": "免赔额", "premium": "保费"}[role]
            if role in ("start", "end"):
                add("✘", p, f"「{label}」认不出日期：{raw}",
                    "改成 2026-12-31 这样（或 Excel 日期格式、2026年12月31日、20261231）；"
                    "只写「12月31日」认不出，要带年份")
            else:
                add("✘", p, f"「{label}」不是数字：{raw}",
                    "只填数字，单位写万元就在旁边注明；写「1000万」也能认，「壹仟万」认不出")
        if not p["no"]:
            add("✘", p, "缺保单号", "每一行都要有保单号：到期提醒、理赔对账都靠它")
        elif len(seen.get(p["no"], [])) > 1:
            rows = "、".join(str(x["row"]) for x in seen[p["no"]])
            if p is seen[p["no"]][0]:
                add("✘", p, f"保单号「{p['no']}」重复（第 {rows} 行）",
                    "一张保单一行：续保的新保单换了号就分开写；确实是同一张的，合并成一行")
        if not p["kind_raw"]:
            add("✘", p, "缺险种", "补上险种：财产、雇主责任、公众责任、货运、车辆")
        elif p["kind_c"] == "其他":
            add("⚠", p, f"险种「{p['kind_raw']}」认不出",
                "写财产 / 雇主责任 / 公众责任 / 货运 / 车辆；其他险种也认，但归不进这几类汇总")
        if not p["target"]:
            add("⚠", p, "缺保险标的", "补上标的：算保额够不够、查重复投保都要按标的匹配")
        if p["start"] is None:
            add("✘", p, "缺起保日", "补上起保日：起保日和终保日缺一个，剩余天数和到期判定都不准")
        if p["end"] is None:
            add("✘", p, "缺终保日", "补上终保日：到期提醒靠它")
        if p["start"] and p["end"] and p["end"] <= p["start"]:
            add("✘", p, f"终保日 {fmt_d(p['end'])} 不晚于起保日 {fmt_d(p['start'])}",
                "保险期间另一端要晚于起保日；多半是年份写错了")
        if p["insured"] is None:
            add("⚠", p, "缺保额或保额不是数字", "补上保额：覆盖率、人均保额、缺口都靠它")
        elif p["insured"] <= 0:
            add("⚠", p, f"保额是 {n2(p['insured'])}，不是正数", "核对保额：0 或负数的保单没法算覆盖率")
        if p["premium"] is None:
            add("⚠", p, "缺保费", "补上保费：按险种汇总保费、赔付率要用")
        if p["status_k"] == "?":
            add("⚠", p, f"状态「{p['status_raw']}」认不出",
                "写有效 / 已退保 / 待生效；空着当有效处理")
        if p["bucket"] == "已过期" and "到期未续" in p["flags"]:
            add("✘", p, f"保单 {fmt_d(p['end'])} 到期，没有接续的保单",
                "今天确认是否续保：没续的补办，续了的新保单把起保日接上，别让保障断档")
        elif p["bucket"] in ("30 天内到期", "今天到期"):
            add("⚠", p, f"还有 {p['left']} 天到期（{fmt_d(p['end'])}）",
                "提前 30 天就要走续保流程：核保、报价、比价都要时间")
        elif p["bucket"] == "90 天内到期":
            add("·", p, f"还有 {p['left']} 天到期（{fmt_d(p['end'])}）",
                "可以开始比价了，老保单的免赔额和特别约定也要一起看")

    for k, ps in dup_groups(items, today).items():
        nos = "、".join(p["no"] or "（没写保单号）" for p in ps)
        add("⚠", ps[0], f"同一标的「{ps[0]['target']}」同一险种「{ps[0]['kind_c']}」有 {len(ps)} 张有效保单（{nos}）",
            "确认是不是重复投保：同一个标的、同一个险种多买一份，多数条款不会重复赔，多买的退掉；"
            "确实是分批承保或共保的，在备注里写明份额")

    for r in coverage(items, assets, today, cover):
        if r["asset"] is None:
            continue
        for p in r["policies"]:
            if not is_active(p, today):
                continue
            if r["short"]:
                add("⚠", p, f"标的「{r['target']}」保额合计 {wan(r['insured'])}，"
                            f"资产 {wan(r['asset'])}，覆盖 {pct(r['rate'])}，缺口 {wan(r['gap'])}",
                    "按资产实际价值补保额：设备按重置价值、存货按最大库存；"
                    "缺口大的先补，别等出险才发现不够赔")
        if r["n"] == 0:
            add("⚠", {"no": "（没有保单）", "row": assets[r["key"]]["row"]},
                f"资产「{r['target']}」（{wan(r['asset'])}）没有对应的财产险保单",
                "确认是不是漏保：厂房、设备、存货都要有保单兜着")

    n, total, per = headcount(items, staff)
    if n and per is not None and per < per_head:
        add("·", {"no": "（雇主责任险）", "row": 1},
            f"雇主责任险保额合计 {wan(total)}，按 {n2(n, 0)} 人算人均 {wan(per)}，低于参考线 {wan(per_head)}",
            "按当地工伤保险办法、岗位风险和行业惯例定人均保额；这个参考线可以用 --per-head 改")

    order = {"✘": 0, "⚠": 1, "·": 2}
    prob.sort(key=lambda p: (order[p[0]], p[2]))
    return prob


# ---------- 打印 ----------

def dw(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n, right=False):
    s = "" if s is None else str(s)
    k = max(n - dw(s), 0)
    return " " * k + s if right else s + " " * k


def print_table(head, rows):
    if not rows:
        return
    widths = [max([dw(h)] + [dw(r[i]) for r in rows]) for i, h in enumerate(head)]
    print("  ".join(pad(h, widths[i]) for i, h in enumerate(head)))
    print("  ".join("-" * w for w in widths))
    for r in rows:
        print("  ".join(pad(v, widths[i], right=(i > 0 and bool(re.fullmatch(r"-?[\d,.%]+", str(v)))))
                       for i, v in enumerate(r)))


# ---------- Excel ----------

def write_xlsx(out, items, assets, claims, today, meta, cover, per_head, staff=None):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    green = PatternFill("solid", fgColor="E2EFDA")
    grey = PatternFill("solid", fgColor="EDEDED")

    cov = coverage(items, assets, today, cover)
    cov_map = {r["key"]: r for r in cov}
    n, total_emp, per = headcount(items, staff)
    active = [p for p in items if p["active"]]
    prem = sum(p["premium"] or 0 for p in items)
    insured_all = sum(p["insured"] or 0 for p in items if p["active"])
    claim_sum = sum(c["amount"] or 0 for c in claims)
    buckets = {b: sum(1 for p in items if p["bucket"] == b)
               for b in ("已过期", "今天到期", "30 天内到期", "90 天内到期", "正常", "数据不完整")}
    buckets["数据不完整"] = sum(1 for p in items if "数据不完整" in p["flags"])
    dup = dup_groups(items, today)
    short_n = sum(1 for r in cov if r["short"])

    wb = Workbook()
    ws = wb.active
    ws.title = "保单明细"
    ws["A1"] = f"企业保险台账（基准日 {today.isoformat()}）"
    ws["A1"].font = Font(bold=True, size=13)
    lines = [
        f"共 {len(items)} 张保单，其中有效 {len(active)} 张；险种 {len({p['kind_c'] for p in items if p['kind_c']})} 类、"
        f"标的 {len({p['target'] for p in items if p['target']})} 个",
        f"有效保单保额合计 {wan(insured_all)}，保费合计 {wan(prem)}，已赔付 {wan(claim_sum)}",
        f"到期：已过期 {buckets['已过期']}、今天到期 {buckets['今天到期']}、"
        f"30 天内 {buckets['30 天内到期']}、90 天内 {buckets['90 天内到期']}、正常 {buckets['正常']}、"
        f"日期不全 {buckets['数据不完整']}",
        f"保额不足 {short_n} 个标的（覆盖率低于 {pct(cover, 0)} 算不足），重复投保 {len(dup)} 组；"
        f"雇主责任险人均保额 {wan(per)}（{n2(n, 0)} 人）" if n else
        f"保额不足 {short_n} 个标的（覆盖率低于 {pct(cover, 0)} 算不足），重复投保 {len(dup)} 组",
        "保额够不够要结合资产实际价值、免赔额和条款看；理赔以保险公司核赔结论为准。",
    ]
    if meta:
        lines += list(meta)
    for i, t in enumerate(lines, 2):
        ws.cell(i, 1, t)
    hrow = 2 + len(lines) + 1
    head = ["序号", "保单号", "险种", "保险标的", "保额", "免赔额", "保费", "起保日", "终保日",
            "剩余天数", "到期分档", "是否有效", "保险公司", "经纪人", "已赔付", "覆盖率",
            "缺口", "问题", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(hrow, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.freeze_panes = ws.cell(hrow + 1, 4)
    for j, w in enumerate([5, 17, 10, 22, 12, 10, 11, 11, 11, 8, 12, 8, 18, 10, 11, 9, 11, 26, 20], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    rows = sorted(items, key=lambda p: (not p["active"], p["end"] or date(2100, 1, 1)))
    for i, p in enumerate(rows, hrow + 1):
        c_ = cov_map.get(norm(p["target"])) if p["kind_c"] == "财产" else None
        vals = [i - hrow, p["no"], p["kind_raw"] or p["kind_c"], p["target"], p["insured"],
                p["deductible"], p["premium"], p["start"], p["end"], p["left"], p["bucket"],
                "有效" if p["active"] else ("已退保" if p["status_k"] == "void" else "不在保期"),
                p["company"], p["broker"], p["claims"] or None,
                c_["rate"] if c_ and c_["rate"] is not None else None,
                c_["gap"] if c_ and c_["gap"] else None,
                "；".join(p["flags"]) or "", p["note"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            if j in (8, 9):
                c.number_format = "yyyy-mm-dd"
            elif j in (5, 6, 7, 15, 17):
                c.number_format = "#,##0"
            elif j == 16:
                c.number_format = "0.0%"
            if j in (1, 10, 11, 12):
                c.alignment = Alignment(horizontal="center")
        if "到期未续" in p["flags"]:
            for j in (9, 11):
                ws.cell(i, j).fill = red
        elif "数据不完整" in p["flags"]:
            for j in (8, 9, 11):
                ws.cell(i, j).fill = yellow
        elif p["bucket"] in ("今天到期", "30 天内到期"):
            for j in (9, 11):
                ws.cell(i, j).fill = yellow
        elif p["bucket"] == "90 天内到期":
            ws.cell(i, 11).fill = green
        if not p["active"] and p["status_k"] == "void":
            for j in range(1, len(head) + 1):
                ws.cell(i, j).fill = grey

    # 按险种
    sh = wb.create_sheet("按险种")
    head2 = ["险种", "保单数", "有效保单", "保额合计", "保费合计", "已赔付", "赔付率",
             "到期未续", "30 天内到期", "人均保额"]
    for j, h in enumerate(head2, 1):
        c = sh.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    sh.freeze_panes = "B2"
    for j, w in enumerate([12, 9, 9, 14, 13, 12, 9, 10, 11, 12], 1):
        sh.column_dimensions[get_column_letter(j)].width = w
    row = 2
    for label in KIND_LABEL:
        ps = [p for p in items if p["kind_c"] == label]
        if not ps:
            continue
        prem_k = sum(p["premium"] or 0 for p in ps)
        claim_k = sum(p["claims"] or 0 for p in ps)
        per_k = None
        if label == "雇主责任":
            staff = n or None
            tot = sum(p["insured"] or 0 for p in ps)
            per_k = tot / staff if staff else None
        vals = [label, len(ps), sum(1 for p in ps if p["active"]),
                sum(p["insured"] or 0 for p in ps if p["active"]), prem_k,
                claim_k or None, (claim_k / prem_k) if prem_k else None,
                sum(1 for p in ps if "到期未续" in p["flags"]),
                sum(1 for p in ps if p["bucket"] in ("30 天内到期", "今天到期")), per_k]
        for j, v in enumerate(vals, 1):
            c = sh.cell(row, j, v)
            if j in (4, 5, 6, 10):
                c.number_format = "#,##0"
            elif j == 7:
                c.number_format = "0.0%"
            elif j in (2, 3, 8, 9):
                c.alignment = Alignment(horizontal="center")
        if vals[7]:
            sh.cell(row, 8).fill = red
        row += 1
    sh.cell(row, 1, "合计").font = Font(bold=True)
    sh.cell(row, 2, len(items))
    sh.cell(row, 3, len(active))
    sh.cell(row, 4, sum(p["insured"] or 0 for p in active)).number_format = "#,##0"
    sh.cell(row, 5, prem).number_format = "#,##0"
    sh.cell(row, 6, claim_sum or None).number_format = "#,##0"

    # 缺口清单
    sh = wb.create_sheet("缺口清单")
    head3 = ["标的", "资产价值", "有效保单保额合计", "覆盖率", "缺口", "保单数", "问题", "建议"]
    for j, h in enumerate(head3, 1):
        c = sh.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    sh.freeze_panes = "B2"
    for j, w in enumerate([24, 13, 16, 9, 13, 8, 34, 44], 1):
        sh.column_dimensions[get_column_letter(j)].width = w
    nrow = 2
    for r in cov:
        if not r["flags"] and not r["short"]:
            continue
        if r["n"] == 0:
            adv = "确认资产清单里这项要不要保：厂房、设备、存货漏保，出险就是全损自担"
        elif r["n_active"] == 0:
            adv = "保单都不在有效期内：先续保，再核保额"
        elif r["insured"] == 0:
            adv = "保单在，但没填保额：按资产价值补保额，再核覆盖率"
        elif r["short"]:
            adv = f"补 {wan(r['gap'])}：设备按重置价值、存货按最大库存估，别按账面原值"
        else:
            adv = "按条款核对免赔额和不足额投保比例赔付条款"
        vals = [r["target"], r["asset"], r["insured"] or None,
                r["rate"], r["gap"] or None, r["n"], "；".join(r["flags"]), adv]
        for j, v in enumerate(vals, 1):
            c = sh.cell(nrow, j, v)
            if j in (2, 3, 5):
                c.number_format = "#,##0"
            elif j == 4:
                c.number_format = "0.0%"
        if r["short"] or r["n_active"] == 0:
            for j in (3, 4, 5):
                sh.cell(nrow, j).fill = red
        elif r["n"] == 0:
            for j in (1, 2, 7):
                sh.cell(nrow, j).fill = yellow
        nrow += 1
    if nrow == 2:
        sh.cell(2, 1, "—")
        sh.cell(2, 2, "没有覆盖不足的标的")

    # 理赔记录
    sh = wb.create_sheet("理赔记录")
    head4 = ["序号", "日期", "保单号", "险种", "赔付金额", "状态", "备注"]
    for j, h in enumerate(head4, 1):
        c = sh.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    by_no = {p["no"]: p for p in items if p["no"]}
    for j, w in enumerate([5, 11, 18, 12, 12, 10, 34], 1):
        sh.column_dimensions[get_column_letter(j)].width = w
    for i, c in enumerate(sorted(claims, key=lambda c: (c["date"] or date(2100, 1, 1))), 2):
        p = by_no.get(c["no"])
        vals = [i - 1, c["date"], c["no"], p["kind_raw"] if p else "", c["amount"],
                c["status"], c["note"]]
        for j, v in enumerate(vals, 1):
            cell = sh.cell(i, j, v)
            if j == 2:
                cell.number_format = "yyyy-mm-dd"
            elif j == 5:
                cell.number_format = "#,##0"
    if not claims:
        sh.cell(2, 1, "—")
        sh.cell(2, 2, "没有理赔记录（可以用 --claims 指定理赔表）")

    wb.save(str(out))
    return {"prem": prem, "insured": insured_all, "claim": claim_sum, "per": per,
            "staff": n, "buckets": buckets, "short": short_n, "dup": len(dup)}


# ---------- 日历 ----------

def ics_esc(s):
    return (str(s).replace("\\", "\\\\").replace(";", "\\;").replace(",", "\\,")
            .replace("\r\n", "\\n").replace("\n", "\\n"))


def ics_fold(line):
    if len(line.encode("utf-8")) <= 75:
        return line
    out, cur, n = [], "", 0
    for ch in line:
        bl = len(ch.encode("utf-8"))
        if n + bl > 73:
            out.append(cur)
            cur, n = "", 1
        cur += ch
        n += bl
    out.append(cur)
    return "\r\n ".join(out)


def ics_uid(text):
    return hashlib.md5(text.encode("utf-8")).hexdigest()[:24] + "@hopkit"


def write_ics(out, events):
    stamp = datetime.now().strftime("%Y%m%dT%H%M%SZ")
    lines = ["BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//Hopkit//保险到期 提醒//CN",
             "CALSCALE:GREGORIAN", "METHOD:PUBLISH", "X-WR-CALNAME:保险到期提醒"]
    seen = set()
    for ev in events:
        uid = ics_uid(f"{ev['kind']}|{ev['no']}|{ev['date'].isoformat()}")
        if uid in seen:
            continue
        seen.add(uid)
        d = ev["date"]
        lines += [
            "BEGIN:VEVENT",
            f"UID:{uid}",
            f"DTSTAMP:{stamp}",
            f"DTSTART;VALUE=DATE:{d.strftime('%Y%m%d')}",
            f"DTEND;VALUE=DATE:{(d + timedelta(days=1)).strftime('%Y%m%d')}",
            f"SUMMARY:{ics_esc(ev['summary'])}",
            f"DESCRIPTION:{ics_esc(ev['desc'])}",
            f"CATEGORIES:{ics_esc(ev['kind'])}",
            "TRANSP:TRANSPARENT",
            "BEGIN:VALARM",
            "ACTION:DISPLAY",
            "TRIGGER:PT9H",
            f"DESCRIPTION:{ics_esc(ev['summary'])}",
            "END:VALARM",
            "END:VEVENT",
        ]
    lines.append("END:VCALENDAR")
    out.write_bytes(("\r\n".join(ics_fold(x) for x in lines) + "\r\n").encode("utf-8"))


def build_events(items, today):
    ev = []
    for p in items:
        if p["end"] is None or p["status_k"] == "void":
            continue
        left = (p["end"] - today).days
        if left < 0:
            continue
        for n in REMIND_DAYS:
            rd = max(p["end"] - timedelta(days=n), today)
            ev.append({
                "kind": f"保险到期-{n}天", "no": p["no"], "date": rd,
                "summary": f"保险到期：{p['no']} {p['kind_raw'] or p['kind_c']} 还剩 {left} 天",
                "desc": (f"标的 {p['target'] or '—'}｜终保日 {fmt_d(p['end'])}｜保额 "
                         f"{wan(p['insured'])}｜保费 {wan(p['premium'])}｜{p['company'] or '—'}。"
                         "提前走续保：核保、报价、比价都要时间。"),
            })
    ev.sort(key=lambda x: (x["date"], x["no"]))
    return ev


# ---------- 命令 ----------

def pick_policy_sheet(sheets):
    best = None
    for name, rows in sheets:
        hrow, cols = find_header(rows, POLICY_ALIASES, POLICY_ORDER, score_policy)
        if hrow is None:
            continue
        sc = score_policy(cols)
        if best is None or sc > best[0]:
            best = (sc, name, rows, hrow, cols)
    return best


def pick_asset_sheet(sheets, skip=None):
    best = None
    for name, rows in sheets:
        if skip is not None and name == skip:
            continue
        hrow, cols = find_header(rows, ASSET_ALIASES, ASSET_ORDER, score_asset)
        if hrow is None or "target" not in cols or "value" not in cols:
            continue
        sc = score_asset(cols)
        if best is None or sc > best[0]:
            best = (sc, name, rows, hrow, cols)
    return best


def pick_claim_sheet(sheets, skip=()):
    best = None
    for name, rows in sheets:
        if name in skip:
            continue
        hrow, cols = find_header(rows, CLAIM_ALIASES, CLAIM_ORDER, score_claim)
        if hrow is None or "no" not in cols or "amount" not in cols:
            continue
        sc = score_claim(cols)
        if best is None or sc > best[0]:
            best = (sc, name, rows, hrow, cols)
    return best


def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    sheets = open_book(f, getattr(a, "sheet", None))
    best = pick_policy_sheet(sheets)
    if best is None:
        raise hk.UserError("没认出保单表：表头至少要有 保单号、险种、终保日 三列，表头放在前几行，别合并单元格")
    _, psheet, rows, hrow, cols = best
    for role in ("no", "end"):
        if role not in cols:
            raise hk.UserError(f"没认出「{POLICY_NAME[role]}」列：表头写成 "
                               + " / ".join(POLICY_ALIASES[role][:4]))
    recs = parse_policies(rows, hrow, cols)
    if not recs:
        raise hk.UserError("表头认出来了，但一张保单也没读到：检查是不是从表头下面就开始空着")

    assets, asrc = {}, ""
    if getattr(a, "assets", None):
        af = hk.need_file(a.assets, ".xlsx", ".xlsm", ".csv", ".xls")
        best = pick_asset_sheet(open_book(af))
        if best is None:
            raise hk.UserError("--assets 这个文件里没认出资产表：表头要有 标的 和 资产价值")
        _, aname, arows, ahrow, acols = best
        assets = parse_assets(arows, ahrow, acols)
        asrc = f"{af.name} · {aname}"
    else:
        best = pick_asset_sheet(sheets, skip=psheet)
        if best is not None:
            _, aname, arows, ahrow, acols = best
            assets = parse_assets(arows, ahrow, acols)
            asrc = f"{f.name} · {aname}"

    claims, csrc = [], ""
    if getattr(a, "claims", None):
        cf = hk.need_file(a.claims, ".xlsx", ".xlsm", ".csv", ".xls")
        best = pick_claim_sheet(open_book(cf))
        if best is None:
            raise hk.UserError("--claims 这个文件里没认出理赔表：表头要有 保单号 和 赔付金额")
        _, cname, crows, chrow, ccols = best
        claims = parse_claims(crows, chrow, ccols)
        csrc = f"{cf.name} · {cname}"
    else:
        skip = {psheet} | ({aname} if asrc else set())
        best = pick_claim_sheet(sheets, skip=skip)
        if best is not None:
            _, cname, crows, chrow, ccols = best
            claims = parse_claims(crows, chrow, ccols)
            csrc = f"{f.name} · {cname}"

    for p in recs:
        for c in claims:
            if p["no"] and c["no"] == p["no"]:
                p["claim_n"] += 1
                p["claims"] += c["amount"] or 0

    today = date.today()
    if getattr(a, "today", None):
        d = parse_date(a.today)
        if d is None:
            raise hk.UserError("--today 要写成 2026-12-05 这样")
        today = d

    cover = getattr(a, "cover", 0.8)
    if cover is None:
        cover = 0.8
    if cover > 1:
        cover = cover / 100.0
    if not (0 < cover <= 1.0):
        raise hk.UserError("--cover 要写成 0.8 或 80（覆盖率低于它就标保额不足），不能为 0 或负数")
    items = [enrich(p, today, recs) for p in recs]
    prob = validate(items, assets, today, cover, getattr(a, "per_head", None) or 200000.0,
                    getattr(a, "staff", None))
    if getattr(a, "staff", None) is not None and a.staff <= 0:
        raise hk.UserError("--staff 要写正整数（员工人数）")
    return f, psheet, cols, items, assets, claims, prob, today, asrc, csrc, cover


def cmd_audit(a):
    f, psheet, cols, items, assets, claims, prob, today, asrc, csrc, cover = load(a)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(out_dir / "企业保险台账.xlsx")
    ics = hk.new_path(out_dir / "保险到期提醒.ics")

    meta = [f"数据来源：{f.name}（工作表「{psheet}」）"
            + (f"，资产价值来自 {asrc}" if asrc else "，没有资产表（覆盖率算不出来）")
            + (f"，理赔记录来自 {csrc}" if csrc else "")
            + "；表改过之后要重新跑。"]
    st = write_xlsx(xls, items, assets, claims, today, meta, cover,
                    getattr(a, "per_head", None) or 200000.0,
                    getattr(a, "staff", None))
    events = build_events(items, today)
    write_ics(ics, events)

    bad = [p for p in prob if p[0] == "✘"]
    warn = [p for p in prob if p[0] == "⚠"]
    b = st["buckets"]
    print(f"读表：{f.name}（工作表「{psheet}」）　{len(items)} 张保单　基准日 {today.isoformat()}")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(POLICY_NAME[r] for r in POLICY_ORDER if r in cols)
          + (f"　资产表：{asrc}" if asrc else "　没有资产表")
          + (f"　理赔表：{csrc}" if csrc else ""))

    print(f"\n一、到期与状态（有效 {sum(1 for p in items if p['active'])} 张）")
    print(f"  已过期 {b['已过期']}（其中到期未续 "
          f"{sum(1 for p in items if '到期未续' in p['flags'])}）｜今天到期 {b['今天到期']}"
          f"｜30 天内 {b['30 天内到期']}｜90 天内 {b['90 天内到期']}"
          f"｜正常 {b['正常']}｜日期不全 {b['数据不完整']}")
    due = [p for p in items if p["bucket"] in ("已过期", "今天到期", "30 天内到期")
           or "到期未续" in p["flags"]]
    rows = [[p["no"], (p["kind_raw"] or p["kind_c"])[:8], p["target"][:14], fmt_d(p["end"]),
             p["left"] if p["left"] is not None else "—", p["bucket"],
             "、".join(p["flags"]) or ""] for p in sorted(due, key=lambda p: (p["end"] or date(2100, 1, 1)))[:10]]
    if rows:
        print_table(["保单号", "险种", "标的", "终保日", "剩余天", "分档", "提醒"], rows)
        if len(due) > 10:
            print(f"  （还有 {len(due) - 10} 张，见「保单明细」）")
    else:
        print("  没有 30 天内到期或已过期的保单。")

    print("\n二、按险种汇总保费和保额")
    rows = []
    for label in KIND_LABEL:
        ps = [p for p in items if p["kind_c"] == label]
        if not ps:
            continue
        prem = sum(p["premium"] or 0 for p in ps)
        ins = sum(p["insured"] or 0 for p in ps if p["active"])
        cl = sum(p["claims"] or 0 for p in ps)
        rows.append([label, len(ps), sum(1 for p in ps if p["active"]), wan(ins), wan(prem),
                     wan(cl) if cl else "—", pct(cl / prem) if prem else "—"])
    rows.append(["合计", len(items), sum(1 for p in items if p["active"]), wan(st["insured"]),
                 wan(st["prem"]), wan(st["claim"]) if st["claim"] else "—",
                 pct(st["claim"] / st["prem"]) if st["prem"] else "—"])
    print_table(["险种", "保单", "有效", "保额合计", "保费合计", "已赔付", "赔付率"], rows)

    print(f"\n三、保障缺口（覆盖率 = 有效保单保额 ÷ 资产价值，低于 {pct(cover, 0)} 算不足）")
    cov = coverage(items, assets, today, cover)
    rows = []
    for r in cov:
        if not r["flags"] and not r["short"]:
            continue
        rows.append([r["target"][:16], wan(r["asset"]) if r["asset"] is not None else "—",
                     wan(r["insured"]), pct(r["rate"]) if r["rate"] is not None else "—",
                     wan(r["gap"]) if r["gap"] else "—", "；".join(r["flags"])])
    if rows:
        print_table(["标的", "资产价值", "保额合计", "覆盖率", "缺口", "说明"], rows[:12])
    else:
        print("  每个标的的保额都够了。")
    if st["staff"]:
        print(f"  雇主责任险：保额合计 {wan(sum(p['insured'] or 0 for p in items if p['kind_c'] == '雇主责任'))}，"
              f"{n2(st['staff'], 0)} 人，人均 {wan(st['per'])}（参考线 20 万/人，可用 --per-head 改）")
    if st["dup"]:
        print(f"  重复投保 {st['dup']} 组：")
        for (t, k), ps in dup_groups(items, today).items():
            print(f"    · {k}｜{ps[0]['target']}：" + "、".join(p["no"] for p in ps))

    print(f"\n数据检查：✘ {len(bad)} 条，⚠ {len(warn)} 条" + ("（先跑 check 看怎么改）" if bad else ""))
    print("\n已生成：")
    print(f"  {xls}")
    print("    4 张表：保单明细（一张保单一行，到期未续标红、日期不全标黄）、按险种、缺口清单、理赔记录")
    print(f"  {ics}")
    print(f"    {len(events)} 条日历：到期前 30 天、7 天、1 天各一条")
    print(f"\n{DISCLAIM}")
    return 0


def cmd_check(a):
    if not getattr(a, "file", None):
        return self_test()
    f, psheet, cols, items, assets, claims, prob, today, asrc, csrc, cover = load(a)
    bad = [p for p in prob if p[0] == "✘"]
    warn = [p for p in prob if p[0] == "⚠"]
    info = [p for p in prob if p[0] == "·"]
    print(f"保险台账检查：{f.name}（工作表「{psheet}」）　{len(items)} 张保单　基准日 {today.isoformat()}")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(POLICY_NAME[r] for r in POLICY_ORDER if r in cols))
    print()

    def dump(items_, tag, head):
        if not items_:
            print(f"{tag} {head}（0）")
            return
        print(f"{tag} {head}（{len(items_)}）")
        for i, (lv, no, rn, what, fix) in enumerate(items_, 1):
            print(f"  {i}. {no}（第 {rn} 行）　{what}")
            print(f"     怎么改：{fix}")

    dump(bad, "✘", "必须改：不改的话到期判定、覆盖率和提醒都会算错")
    print()
    dump(warn, "⚠", "留意：缺项、重复投保、保额不足")
    print()
    dump(info, "·", "看情况：90 天内到期、人均保额")
    print(f"\n合计：{len(items)} 张保单，✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
    if bad:
        print("先把 ✘ 改掉，再跑 audit；不然到期清单和缺口清单都不可信。")
        return 2
    print("✘ 没有；可以跑 audit 出台账、缺口清单和到期提醒。")
    return 0


# ---------- 自检 ----------

def self_test():
    bad = 0

    def chk(cond, msg):
        nonlocal bad
        if not cond:
            print(f"  ✘ {msg}")
            bad += 1

    def eq(got, want, msg, tol=1e-6):
        if got is None or want is None:
            chk(got is None and want is None, f"{msg}：算得 {got}，应为 {want}")
        else:
            chk(abs(got - want) <= tol, f"{msg}：算得 {got}，应为 {want}")

    today = date(2026, 12, 6)

    # 1. 到期分档：2026-12-31 剩 25 天 → 30 天内到期；2026-01-01 已过期；2027-06-30 正常
    eq(days_left(date(2026, 12, 31), today), 25, "2026-12-31 到基准日的天数")
    chk(bucket(days_left(date(2026, 12, 31), today)) == "30 天内到期",
        f"剩 25 天应判「30 天内到期」，算得 {bucket(25)}")
    chk(bucket(days_left(date(2026, 1, 1), today)) == "已过期", "2026-01-01 应判已过期")
    chk(bucket(days_left(date(2027, 6, 30), today)) == "正常",
        f"剩 {(date(2027, 6, 30) - today).days} 天应判正常")
    chk(bucket(None) == "数据不完整", "终保日空着应判数据不完整")
    chk(bucket(0) == "今天到期" and bucket(90) == "90 天内到期" and bucket(91) == "正常", "分档边界不对")

    # 2. 保额覆盖率：财产险 1000 万 / 资产 1500 万 = 66.7%，缺口 500 万
    pol = [{"no": "P1", "kind_raw": "财产综合险", "kind_c": "财产", "target": "主厂房及设备",
            "insured": 1000e4, "premium": 2e4, "start": date(2026, 1, 1), "end": date(2026, 12, 31),
            "status_k": "", "staff": None, "claims": 0.0, "claim_n": 0, "note": "", "row": 2, "bad": []}]
    assets = {norm("主厂房及设备"): {"target": "主厂房及设备", "value": 1500e4, "row": 2}}
    items = [enrich(p, today, pol) for p in pol]
    cov = coverage(items, assets, today, 0.8)[0]
    eq(cov["rate"], 1000e4 / 1500e4, "覆盖率 1000 万 ÷ 1500 万")
    chk(abs(cov["rate"] * 100 - 66.7) < 0.05, f"覆盖率应是 66.7%，算得 {pct(cov['rate'])}")
    eq(cov["gap"], 500e4, "缺口 1500 万 − 1000 万")
    chk(cov["short"], "覆盖率 66.7% 低于 80%，应标保额不足")
    chk(coverage(items, assets, today, 1.0)[0]["short"], "阈值按 100% 也应判不足")

    # 3. 雇主责任险人均：100 万 / 50 人 = 2 万
    emp = [{"no": "P2", "kind_raw": "雇主责任险", "kind_c": "雇主责任", "target": "全体员工",
            "insured": 100e4, "premium": 5000.0, "start": date(2026, 1, 1), "end": date(2026, 12, 31),
            "status_k": "", "staff": 50.0, "claims": 0.0, "claim_n": 0, "note": "", "row": 3, "bad": []}]
    n, total, per = headcount(emp, None)
    eq(n, 50, "员工人数 50")
    eq(per, 20000, "人均保额 100 万 ÷ 50 人")
    chk(abs(per / 1e4 - 2.0) < 1e-9, f"人均应是 2 万，算得 {wan(per)}")
    n2_, total2, per2 = headcount(emp, 80)
    eq(per2, 100e4 / 80, "--staff 80 覆盖保单上的人数")

    # 4. 到期未续：2026-01-01 到期、没有接续保单
    exp = dict(pol[0])
    exp.update({"no": "P3", "target": "办公楼", "insured": 500e4,
                "start": date(2025, 1, 1), "end": date(2026, 1, 1)})
    e = enrich(exp, today, [exp])
    chk("到期未续" in e["flags"], f"已过期且没有接续保单应标「到期未续」，实际 {e['flags']}")
    renew = dict(exp)
    renew.update({"no": "P4", "start": date(2026, 1, 2), "end": date(2027, 1, 1)})
    e2 = enrich(exp, today, [exp, renew])
    chk("已续保" in e2["flags"], f"有接续保单应标「已续保」，实际 {e2['flags']}")

    # 5. 重复投保：同一标的同一险种两张有效保单
    d1 = dict(pol[0])
    d2 = dict(pol[0])
    d2.update({"no": "P5"})
    items5 = [enrich(d1, today, [d1, d2]), enrich(d2, today, [d1, d2])]
    chk(len(dup_groups(items5, today)) == 1, "同一标的同一险种两张有效保单应算 1 组重复投保")
    d3 = dict(pol[0])
    d3.update({"no": "P6", "kind_raw": "公众责任险", "kind_c": "公众责任"})
    items6 = [enrich(d1, today, [d1, d3]), enrich(d3, today, [d1, d3])]
    chk(len(dup_groups(items6, today)) == 0, "不同险种不算重复投保")

    # 6. 数据不完整：缺终保日
    inc = dict(pol[0])
    inc.update({"no": "P7", "end": None})
    e7 = enrich(inc, today, [inc])
    chk("数据不完整" in e7["flags"] and e7["bucket"] == "数据不完整", "缺终保日应标「数据不完整」")

    # 7. 数字：万元写法
    chk(to_num("1000万") == 1000e4, "1000万 应读成 10000000")
    chk(to_num("1,000") == 1000, "1,000 应读成 1000")
    chk(to_num("待定") is None, "「待定」不是数字")
    chk(parse_date("2026-12-31") == date(2026, 12, 31), "日期 2026-12-31 认不出")
    chk(parse_date("2026年12月31日") == date(2026, 12, 31), "日期 2026年12月31日 认不出")

    if bad:
        print(f"结论：{bad} 项对不上，先别用。")
        return 2
    print("  ✔ 到期分档（剩 25 天 → 30 天内到期；2026-01-01 → 已过期；分档边界 0/90/91）")
    print("  ✔ 覆盖率 1000 万 ÷ 1500 万 = 66.7%、缺口 500 万、阈值 80% 和 100% 都判不足")
    print("  ✔ 雇主责任险人均 100 万 ÷ 50 人 = 2 万，--staff 可覆盖")
    print("  ✔ 到期未续 / 已续保、重复投保按标的+险种、缺终保日判数据不完整")
    print("  ✔ 万元和千分位数字、日期识别")
    print("结论：引擎正常，可以 audit。")
    return 0


# ---------- 示例 ----------

def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    today = date.today()
    if getattr(a, "today", None):
        d = parse_date(a.today)
        if d is None:
            raise hk.UserError("--today 要写成 2026-12-05 这样")
        today = d

    def d(n):
        return today + timedelta(days=int(n))

    out = Path(a.out).expanduser() if getattr(a, "out", None) else Path.cwd() / "保单清单.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "保单清单.xlsx"
    out = hk.new_path(out)

    # 保单号, 险种, 标的, 保额, 免赔额, 保费, 起保日, 终保日, 保险公司, 经纪人, 状态, 员工人数
    rows = [
        ("BD-2026-001", "财产综合险", "主厂房及设备", 1000e4, 5000, 1.8e4, d(-340), d(25),
         "永安财险", "华信经纪", "有效", None),
        ("BD-2026-002", "财产综合险", "存货", 600e4, 2000, 1.2e4, d(-340), d(25),
         "永安财险", "华信经纪", "有效", None),
        ("BD-2026-003", "财产综合险", "办公楼", 500e4, 1000, 8000, d(-200), d(120),
         "人保财险", "华信经纪", "有效", None),
        ("BD-2026-004", "财产综合险", "办公楼", 300e4, 1000, 5000, d(-100), d(200),
         "太平洋财险", "自行投保", "有效", None),
        ("BD-2026-005", "雇主责任险", "全体员工", 100e4, 0, 6000, d(-300), d(65),
         "平安财险", "华信经纪", "有效", 50),
        ("BD-2026-006", "公众责任险", "厂区对外营业区域", 200e4, 1000, 5000, d(-340), d(25),
         "人保财险", "华信经纪", "有效", None),
        ("BD-2026-007", "货运险", "年度公路货运", 300e4, 500, 9000, d(-460), d(-40),
         "太平洋财险", "鑫诚经纪", "有效", None),
        ("BD-2026-008", "车辆保险", "沪A12345 商务车", 30e4, 500, 4200, d(-160), d(205),
         "平安财险", "自行投保", "有效", None),
        # 故意留的问题
        ("BD-2026-009", "财产综合险", "仓库屋顶", None, None, 3000, d(-30), d(335),
         "永安财险", "华信经纪", "有效", None),
        ("BD-2026-010", "机损险", "注塑车间设备", 400e4, 2000, 7000, None, d(50),
         "人保财险", "", "有效", None),
        ("BD-2026-011", "公众责任险", "厂区对外营业区域", 100e4, 1000, 2500, d(-120), d(240),
         "太平洋财险", "自行投保", "有效", None),
    ]

    assets = [("主厂房及设备", 1500e4), ("存货", 600e4), ("办公楼", 800e4), ("仓库屋顶", 120e4),
              ("注塑车间设备", 400e4)]
    claims = [
        (d(-120), "BD-2026-002", 26000, "已结案", "存货受潮，部分退货"),
        (d(-60), "BD-2026-008", 3800, "已结案", "车辆剐蹭"),
        (d(-10), "BD-2026-005", 15000, "处理中", "员工工伤门诊"),
    ]

    wb = Workbook()
    ws = wb.active
    ws.title = "保单清单"
    ws["A1"] = "示例保单清单（保单号、金额、日期都是编的，只用来试 check / audit）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["保单号", "险种", "保险标的", "保额", "免赔额", "保费", "起保日", "终保日",
            "保险公司", "经纪人", "状态", "员工人数"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(rows, 3):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j in (7, 8):
                c.number_format = "yyyy-mm-dd"
            elif j in (4, 5, 6):
                c.number_format = "#,##0"
    for j, w in enumerate([14, 12, 20, 13, 9, 10, 11, 11, 14, 11, 8, 9], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "B3"

    ws2 = wb.create_sheet("资产清单")
    for j, h in enumerate(["标的", "资产价值"], 1):
        c = ws2.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
    for i, (t, v) in enumerate(assets, 2):
        ws2.cell(i, 1, t)
        c = ws2.cell(i, 2, v)
        c.number_format = "#,##0"
    ws2.column_dimensions["A"].width = 20
    ws2.column_dimensions["B"].width = 14

    ws3 = wb.create_sheet("理赔记录")
    for j, h in enumerate(["日期", "保单号", "赔付金额", "状态", "备注"], 1):
        c = ws3.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
    for i, (dt, no, amt, st, note) in enumerate(claims, 2):
        ws3.cell(i, 1, dt).number_format = "yyyy-mm-dd"
        ws3.cell(i, 2, no)
        ws3.cell(i, 3, amt).number_format = "#,##0"
        ws3.cell(i, 4, st)
        ws3.cell(i, 5, note)
    for j, w in enumerate([11, 14, 12, 10, 26], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))
    print(f"已存：{out}（三张表：保单清单 11 张、资产清单 5 项、理赔记录 3 条）")
    print("故意留的问题，用来试 check 能不能找出来：")
    print("  1. BD-2026-007 货运险 " + d(-40).isoformat() + " 到期、没有接续保单 → 到期未续")
    print("  2. BD-2026-001、003、004、005、006 在 30 天内到期（BD-2026-001 的标的只覆盖 66.7%）")
    print("  3. 办公楼（资产 800 万）有两张有效财产险（500 万 + 300 万）→ 重复投保")
    print("  4. BD-2026-009 仓库屋顶没有保额 → 缺保额；BD-2026-010 没填起保日 → 数据不完整")
    print("  5. 主厂房及设备 资产 1500 万、保额 1000 万 → 覆盖率 66.7%、缺口 500 万（保额不足）")
    print("  6. BD-2026-011 和 BD-2026-006 标的、险种都相同 → 公众责任险也有重复投保")
    print("\n接着跑：check 保单清单.xlsx　和　audit 保单清单.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读保单表、能写保险台账 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    print("日历 .ics 是手写的，只用标准库，不需要额外装包；本技能不需要 Word。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="ci.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("audit", help="出保险台账 Excel 和到期提醒日历")
    c.add_argument("file")
    c.add_argument("--sheet", help="Excel 里第几张表")
    c.add_argument("--assets", help="单独的资产清单文件（标的、资产价值）")
    c.add_argument("--claims", help="单独的理赔记录文件（日期、保单号、赔付金额）")
    c.add_argument("--staff", type=int, help="员工人数（保单没填时用）")
    c.add_argument("--cover", type=float, default=0.8,
                   help="保额覆盖率低于多少算不足，默认 0.8；写 1 或 100 就是按 100%%")
    c.add_argument("--per-head", type=float, help="雇主责任险人均保额参考线，默认 20 万")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c.add_argument("--today", help="按哪天算（默认今天），试数据时用")
    c = s.add_parser("check", help="不带文件：用已知算例自检；带文件：查保单表的数据问题")
    c.add_argument("file", nargs="?")
    c.add_argument("--sheet")
    c.add_argument("--assets")
    c.add_argument("--claims")
    c.add_argument("--staff", type=int)
    c.add_argument("--cover", type=float, default=0.8)
    c.add_argument("--per-head", type=float)
    c.add_argument("--today", help="按哪天算（默认今天）")
    c = s.add_parser("sample", help="造一份 11 张保单 + 资产清单 + 理赔记录的示例表，故意留 6 处问题")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    c.add_argument("--today", help="按哪天算（默认今天）")
    return hk.run(p, {"audit": cmd_audit, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
