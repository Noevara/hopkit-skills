"""特种设备台账：读设备台账（设备编号、名称、类别、使用地点、使用登记证号、上次检验日期、
下次检验日期、检验结论、维保单位、维保合同到期、作业人员证号、作业证到期、状态），
算检验、维保、作业证的剩余天数并分档（已超期 / 30 天内 / 60 天内 / 正常，天数可参数），
按类别和地点汇总；查登记证号重复、下次检验早于上次检验、类别不在枚举、在用但检验不合格、
缺作业证。出台账、到期提醒和异常清单三个 Excel。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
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

DISCLAIM = ("特种设备台账只按表里填的日期算剩余天数：检验周期、维保要求以当地监管部门和检验机构的规定为准，"
            "状态、检验结论以使用单位和监察机构的认定为准。")

DAY1, DAY2 = 30, 60

CATS = ["锅炉", "压力容器", "压力管道", "电梯", "起重机械",
        "场（厂）内专用机动车辆", "客运索道", "大型游乐设施"]
SHORT = {"场（厂）内专用机动车辆": "场车"}
NEED_CERT = set(CATS) - {"压力管道"}   # 压力管道一般不设持证作业人员岗

STATUSES = ("在用", "停用", "报废")
BUCKETS = ("已超期", "30 天内", "60 天内", "正常", "无日期")

ITEMS = [("insp", "检验", "next"), ("maint", "维保", "maint_end"), ("cert", "作业证", "cert_end")]

# ---------- 表头 ----------

ALIASES = {
    "code": ("设备编号", "编号", "设备号", "设备代码", "设备编码", "资产编号", "内部编号"),
    "name": ("设备名称", "名称", "设备", "设备名"),
    "cat": ("类别", "设备类别", "设备种类", "设备类型", "类别名称", "品种"),
    "place": ("使用地点", "地点", "位置", "使用位置", "安装地点", "区域", "车间", "使用场所"),
    "reg": ("使用登记证号", "登记证号", "使用登记证", "注册代码", "登记编号",
            "使用登记证编号", "设备注册代码", "使用登记编号"),
    "last": ("上次检验日期", "上次检验", "最近检验日期", "前次检验日期", "上次检验日", "检验日期"),
    "next": ("下次检验日期", "下次检验", "下次检验日", "检验到期日", "检验有效期至", "下次检验时间"),
    "result": ("检验结论", "检验结果", "结论", "定检结论", "检验评定"),
    "maint_unit": ("维保单位", "维保公司", "保养单位", "维护保养单位", "维保方"),
    "maint_end": ("维保合同到期", "维保到期", "维保到期日", "合同到期日", "维保合同到期日", "保养合同到期"),
    "op_cert": ("作业人员证号", "作业证号", "操作证号", "作业人员证", "操作人员证号", "特种作业证号"),
    "cert_end": ("作业证到期", "作业证到期日", "证书到期", "作业证有效期至", "操作证到期日"),
    "status": ("状态", "使用状态", "设备状态", "运行状态"),
    "note": ("备注", "说明", "备注说明"),
}
ORDER = ["code", "name", "cat", "place", "reg", "last", "next", "result",
         "maint_unit", "maint_end", "op_cert", "cert_end", "status", "note"]
NAMES = {"code": "设备编号", "name": "设备名称", "cat": "类别", "place": "使用地点",
         "reg": "使用登记证号", "last": "上次检验日期", "next": "下次检验日期",
         "result": "检验结论", "maint_unit": "维保单位", "maint_end": "维保合同到期",
         "op_cert": "作业人员证号", "cert_end": "作业证到期", "status": "状态", "note": "备注"}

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


def score_cols(cols):
    if "code" not in cols and "name" not in cols:
        return -1
    if "next" not in cols and "last" not in cols:
        return -1
    return (len(cols) + (3 if "next" in cols else 0) + (2 if "code" in cols else 0)
            + (2 if "cat" in cols else 0) + (2 if "status" in cols else 0))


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


# ---------- 日期和枚举 ----------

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


def squeeze(s):
    return re.sub(r"[\s（）()【】\[\]_\-—/·、,，.。]+", "", str(s or ""))


def cat_of(v):
    t = squeeze(v)
    if not t:
        return "?"
    for c in CATS:
        if squeeze(c) == t:
            return c
    if "锅炉" in t:
        return "锅炉"
    if "索道" in t:
        return "客运索道"
    if "游乐" in t:
        return "大型游乐设施"
    if "专用机动车辆" in t or "叉车" in t or "厂内机动车辆" in t or "观光车" in t or "蓄电池车" in t:
        return "场（厂）内专用机动车辆"
    if "管道" in t:
        return "压力管道"
    if "电梯" in t or "扶梯" in t or "人行道" in t:
        return "电梯"
    if "起重" in t or "葫芦" in t or "天车" in t or "行车" in t or "↑" in t:
        return "起重机械"
    if "容器" in t or "储罐" in t or "储气罐" in t or "反应釜" in t or "换热器" in t or "分离器" in t:
        return "压力容器"
    return "?"


def status_of(v):
    t = squeeze(v)
    if not t:
        return "?"
    if any(k in t for k in ("报废", "注销", "拆除", "待报废")):
        return "报废"
    if any(k in t for k in ("停用", "暂停", "封存", "闲置", "停用中", "未使用")):
        return "停用"
    if any(k in t for k in ("在用", "使用中", "在用中", "运行", "投用", "正常使用")):
        return "在用"
    return "?"


def result_of(v):
    t = squeeze(v)
    if not t:
        return ""
    if any(k in t for k in ("不合格", "不符合", "不通过", "未通过")):
        return "不合格"
    if any(k in t for k in ("合格", "符合", "通过")):
        return "合格"
    return str(v).strip()


def bucket(days, d1, d2):
    if days is None:
        return "无日期"
    if days < 0:
        return "已超期"
    if days <= d1:
        return f"{d1} 天内"
    if days <= d2:
        return f"{d2} 天内"
    return "正常"


# ---------- 解析 ----------

def parse_equips(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        code = str(g("code") or "").strip()
        name = str(g("name") or "").strip()
        if (code or name).startswith(("合计", "小计", "总计", "本页合计")):
            continue
        rec = {
            "row": i + 1,
            "code": code or name,
            "name": name,
            "cat_raw": str(g("cat") or "").strip(),
            "cat": cat_of(g("cat")),
            "place": str(g("place") or "").strip() or "未填地点",
            "reg": str(g("reg") or "").strip(),
            "result": result_of(g("result")),
            "maint_unit": str(g("maint_unit") or "").strip(),
            "op_cert": str(g("op_cert") or "").strip(),
            "status": status_of(g("status")),
            "note": str(g("note") or "").strip(),
        }
        rec["last"] = parse_date(g("last"))
        rec["next"] = parse_date(g("next"))
        rec["maint_end"] = parse_date(g("maint_end"))
        rec["cert_end"] = parse_date(g("cert_end"))
        out.append(rec)
    return out


# ---------- 计算 ----------

def analyze(equips, today, d1=DAY1, d2=DAY2):
    rows = [dict(e) for e in equips]
    problems = []

    def add(lv, who, row, what, fix):
        problems.append({"lv": lv, "who": who, "row": row, "what": what, "fix": fix})

    regs = {}
    for e in rows:
        who = e["code"] or e["name"] or "未编号设备"
        if e["cat"] == "?":
            add("✘", who, e["row"],
                f"类别认不出：「{e['cat_raw'] or '（空）'}」",
                "只能写这 8 类之一：锅炉、压力容器、压力管道、电梯、起重机械、"
                "场（厂）内专用机动车辆、客运索道、大型游乐设施")
        if e["status"] == "?":
            add("✘", who, e["row"], "状态认不出",
                "状态只能写：在用、停用、报废；不写就没法判断该不该提醒")
        for key, label in (("next", "下次检验日期"), ("maint_end", "维保合同到期"), ("cert_end", "作业证到期")):
            raw = e.get(key)
            if key == "next" and raw is None and e["status"] == "在用":
                add("⚠", who, e["row"], "在用设备缺下次检验日期",
                    "补上下次检验日期（或先填上次检验日期）：没有到期日就没法提前约检验")

        if e["next"] is not None and e["last"] is not None and e["next"] < e["last"]:
            add("✘", who, e["row"],
                f"下次检验日期 {e['next']} 早于上次检验日期 {e['last']}",
                "核对哪一个是错的：倒着填的话剩余天数会算成全超期，提醒全乱")
        if e["last"] is not None and e["last"] > today:
            add("⚠", who, e["row"], f"上次检验日期 {e['last']} 在未来",
                "上次检验日期应该是已经发生的日期；刚要做检验的，填计划日期另记")

        if not e["reg"]:
            add("⚠", who, e["row"], "缺使用登记证号",
                "补上特种设备使用登记证编号：执法检查第一项就看这个，没登记的要补办")
        else:
            regs.setdefault(squeeze(e["reg"]), []).append(e)

        if e["status"] == "在用" and e["result"] == "不合格":
            add("✘", who, e["row"], "在用但检验结论是不合格",
                "不合格的特种设备不能继续使用：立即停用挂牌，整改后申请复检，复检合格再投用")

        if e["status"] == "在用" and e["cat"] in NEED_CERT:
            if not e["op_cert"]:
                add("⚠", who, e["row"], f"{e['cat']}在用但缺作业人员证号",
                    "补上持证作业人员的证号：锅炉、压力容器、电梯、起重机械、场车、索道、"
                    "大型游乐设施都要持证操作")
            if e["cert_end"] is None:
                add("⚠", who, e["row"], "缺作业证到期日",
                    "补上作业人员证的到期日：证过期等于无证操作，和检验到期一样要提前提醒")
        if e["status"] == "在用" and e["maint_end"] is None and e["cat"] in ("电梯", "起重机械"):
            add("⚠", who, e["row"], f"{e['cat']}在用但没有维保合同到期日",
                "电梯、起重机械的维保是强制的：补上维保单位和合同到期日")

    for k, es in regs.items():
        if len(es) > 1:
            rws = "、".join(str(x["row"]) for x in es)
            add("⚠", es[0]["code"] or "设备", es[0]["row"],
                f"使用登记证号「{es[0]['reg']}」出现 {len(es)} 次（第 {rws} 行）",
                "一台设备一个登记证号：重号多半是复印台账时重复粘贴，或者一台拆成了两行")

    # 剩余天数和分档
    for e in rows:
        e["inverted"] = bool(e["next"] and e["last"] and e["next"] < e["last"])
        for key, label, field in ITEMS:
            d0 = e.get(field)
            days = (d0 - today).days if d0 is not None else None
            e[key + "_days"] = days
            e[key + "_b"] = bucket(days, d1, d2)
        e["alert"] = e["status"] == "在用"
        keys = [k for k, _, _ in ITEMS]
        worst = None
        for k in keys:
            b = e[k + "_b"]
            if b in ("已超期", f"{d1} 天内", f"{d2} 天内"):
                if worst is None or BUCKETS.index(b) < BUCKETS.index(worst):
                    worst = b
        e["worst"] = worst or ("正常" if any(e[k + "_b"] != "无日期" for k in keys) else "无日期")

    # 超期提醒（只提醒在用）
    for e in rows:
        if e["status"] != "在用":
            continue
        who = e["code"] or e["name"]
        if e["insp_b"] == "已超期":
            if e["inverted"]:
                add("·", who, e["row"],
                    f"下次检验日期 {e['next']} 早于上次检验日期 {e['last']}，剩余天数不可信",
                    "先把日期改对再排检：倒着填的日期会让这台设备一直显示超期，也进不了到期提醒")
            else:
                add("✘", who, e["row"],
                    f"检验已超期 {abs(e['insp_days'])} 天（下次检验 {e['next']}）",
                    "超期未检不能继续使用：马上约检验机构，停用挂牌，复检合格再投用")
        elif e["insp_b"] == f"{d1} 天内":
            add("⚠", who, e["row"],
                f"检验还有 {e['insp_days']} 天到期（下次检验 {e['next']}）",
                f"{d1} 天内到期：这周就报检，检验机构排期一般要提前约")
        if e["maint_b"] == "已超期":
            add("⚠", who, e["row"],
                f"维保合同已到期 {abs(e['maint_days'])} 天（维保单位 {e['maint_unit'] or '未填'}）",
                "续签维保合同：电梯、起重机械没有有效维保，年检过不了")
        elif e["maint_b"] == f"{d1} 天内":
            add("⚠", who, e["row"],
                f"维保合同还有 {e['maint_days']} 天到期（维保单位 {e['maint_unit'] or '未填'}）",
                f"{d1} 天内到期：提前走续签审批，别等到期后补")
        if e["cert_b"] == "已超期":
            add("✘", who, e["row"],
                f"作业人员证已过期 {abs(e['cert_days'])} 天（{e['op_cert'] or '未填证号'}）",
                "证过期就是无证操作：立即换持有效证的人员顶岗，同时安排复审换证")
        elif e["cert_b"] == f"{d1} 天内":
            add("⚠", who, e["row"],
                f"作业人员证还有 {e['cert_days']} 天到期（{e['op_cert'] or '未填证号'}）",
                f"{d1} 天内到期：安排复审，复审要在到期前办，过期要重新考")

    order = {"✘": 0, "⚠": 1, "·": 2}
    problems.sort(key=lambda p: (order[p["lv"]], p["row"] or 0))

    # 汇总
    def tally(es):
        c = {b: 0 for b in (("已超期", f"{d1} 天内", f"{d2} 天内", "正常", "无日期"))}
        for e in es:
            for k, _, _ in ITEMS:
                c[e[k + "_b"]] = c.get(e[k + "_b"], 0) + 1
        return c

    live = [e for e in rows if e["status"] == "在用"]
    stat = {s: [e for e in rows if e["status"] == s] for s in STATUSES}
    stat["?"] = [e for e in rows if e["status"] == "?"]

    by_cat = {}
    for e in rows:
        c = by_cat.setdefault(e["cat"], {"n": 0, "live": 0, "stop": 0, "dead": 0,
                                         "over": 0, "d30": 0, "d60": 0, "ok": 0, "none": 0})
        c["n"] += 1
        if e["status"] == "在用":
            c["live"] += 1
            b = e["worst"]
            key = {"已超期": "over", f"{d1} 天内": "d30", f"{d2} 天内": "d60",
                   "正常": "ok", "无日期": "none"}.get(b, "none")
            c[key] += 1
        elif e["status"] == "停用":
            c["stop"] += 1
        elif e["status"] == "报废":
            c["dead"] += 1

    by_place = {}
    for e in rows:
        p = by_place.setdefault(e["place"], {"n": 0, "live": 0, "over": 0, "d30": 0, "d60": 0, "ok": 0})
        p["n"] += 1
        if e["status"] != "在用":
            continue
        p["live"] += 1
        b = e["worst"]
        p[{"已超期": "over", f"{d1} 天内": "d30", f"{d2} 天内": "d60"}.get(b, "ok")] += 1

    alerts = []
    for e in rows:
        if e["status"] != "在用":
            continue
        for k, label, field in ITEMS:
            if k == "insp" and e["inverted"]:
                continue   # 日期倒挂的，先去改数据，不进提醒
            b = e[k + "_b"]
            if b in ("已超期", f"{d1} 天内", f"{d2} 天内"):
                alerts.append({"e": e, "item": k, "label": label, "bucket": b,
                               "days": e[k + "_days"], "date": e.get(field)})
    alerts.sort(key=lambda x: (x["days"] if x["days"] is not None else 99999, x["e"]["code"]))

    return {"rows": rows, "problems": problems, "live": live, "stat": stat,
            "by_cat": by_cat, "by_place": by_place, "alerts": alerts,
            "tally": tally(live), "tally_all": tally(rows),
            "d1": d1, "d2": d2, "today": today}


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
        print("  ".join(pad(v, widths[i], right=(i > 0 and bool(re.fullmatch(r"-?[\d,.]+", str(v)))))
                       for i, v in enumerate(r)))


def fmt_d(d):
    return "" if d is None else d.isoformat()


def fmt_days(x):
    return "—" if x is None else str(x)


# ---------- Excel ----------

def _style(ws, row, n, head_fill=None):
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    head_fill = head_fill or PatternFill("solid", fgColor="DCE6F1")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    for j in range(1, n + 1):
        c = ws.cell(row, j)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = box


def build_ledger(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    green = PatternFill("solid", fgColor="E2EFDA")
    grey = PatternFill("solid", fgColor="EDEDED")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")

    def bucket_fill(b):
        return {"已超期": red, f"{meta['d1']} 天内": yellow, f"{meta['d2']} 天内": green}.get(b)

    wb = Workbook()
    ws = wb.active
    ws.title = "明细"
    head = ["序号", "设备编号", "设备名称", "类别", "使用地点", "使用登记证号", "状态",
            "上次检验日期", "下次检验日期", "检验剩余天数", "检验分档", "检验结论",
            "维保单位", "维保合同到期", "维保剩余天数", "维保分档",
            "作业人员证号", "作业证到期", "作业证剩余天数", "作业证分档", "提醒", "备注"]
    ws.append([f"特种设备台账（基准日 {meta['today']}，{len(res['rows'])} 台）"])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append([meta["note"]])
    ws.append(head)
    _style(ws, 3, len(head), head_fill)

    r0 = 4
    for i, e in enumerate(sorted(res["rows"], key=lambda x: (CATS.index(x["cat"]) if x["cat"] in CATS else 99, x["code"])), 1):
        ws.append([i, e["code"], e["name"], e["cat"] if e["cat"] != "?" else (e["cat_raw"] or "认不出"),
                   e["place"], e["reg"], e["status"] if e["status"] != "?" else "认不出",
                   fmt_d(e["last"]), fmt_d(e["next"]), e["insp_days"], e["insp_b"], e["result"],
                   e["maint_unit"], fmt_d(e["maint_end"]), e["maint_days"], e["maint_b"],
                   e["op_cert"], fmt_d(e["cert_end"]), e["cert_days"], e["cert_b"],
                   "提醒" if e["alert"] else "不提醒", e["note"]])
        r = r0 + i - 1
        for j in range(1, len(head) + 1):
            ws.cell(r, j).border = box
        for j, k in ((10, "insp_b"), (15, "maint_b"), (19, "cert_b")):
            f = bucket_fill(e[k])
            if f and e["alert"]:
                ws.cell(r, j).fill = f
                ws.cell(r, j - 1).fill = f
        if e["status"] in ("停用", "报废"):
            for j in (7, 21):
                ws.cell(r, j).fill = grey
    tot = r0 + len(res["rows"])
    ws.cell(tot, 1, "合计").font = Font(bold=True)
    ws.cell(tot, 3, f"共 {len(res['rows'])} 台（在用 {len(res['live'])}）").font = Font(bold=True)
    for j in range(1, len(head) + 1):
        ws.cell(tot, j).fill = green
        ws.cell(tot, j).border = box
    for j, w in enumerate([5, 14, 20, 20, 16, 20, 8, 12, 12, 10, 10, 9, 18, 12, 10, 10, 18, 12, 10, 10, 9, 16], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C4"

    # 按类别
    ws2 = wb.create_sheet("按类别")
    head2 = ["类别", "台数", "在用", "停用", "报废", "已超期", f"{meta['d1']} 天内",
             f"{meta['d2']} 天内", "正常", "无日期"]
    ws2.append(head2)
    _style(ws2, 1, len(head2), head_fill)
    order = [c for c in CATS if c in res["by_cat"]] + [c for c in res["by_cat"] if c not in CATS]
    for i, c in enumerate(order, 2):
        v = res["by_cat"][c]
        ws2.append([c if c != "?" else "认不出", v["n"], v["live"], v["stop"], v["dead"],
                    v["over"], v["d30"], v["d60"], v["ok"], v["none"]])
    rlast = len(order) + 1
    ws2.append(["合计", len(res["rows"]), len(res["live"]), len(res["stat"]["停用"]),
                len(res["stat"]["报废"]),
                sum(v["over"] for v in res["by_cat"].values()),
                sum(v["d30"] for v in res["by_cat"].values()),
                sum(v["d60"] for v in res["by_cat"].values()),
                sum(v["ok"] for v in res["by_cat"].values()),
                sum(v["none"] for v in res["by_cat"].values())])
    for r in range(1, rlast + 2):
        for j in range(1, len(head2) + 1):
            ws2.cell(r, j).border = box
            if r == rlast + 1:
                ws2.cell(r, j).font = Font(bold=True)
                ws2.cell(r, j).fill = green
    ws2.cell(rlast + 3, 1, "说明：「已超期 / 30 天内 / 60 天内」按每台设备三个到期项中最急的一项统计，只算在用设备；"
                           "停用、报废不计入提醒。")
    ws2.merge_cells(start_row=rlast + 3, start_column=1, end_row=rlast + 3, end_column=10)
    for j, w in enumerate([22, 8, 8, 8, 8, 9, 10, 10, 8, 9], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    # 按地点
    ws3 = wb.create_sheet("按地点")
    head3 = ["使用地点", "台数", "在用", "已超期", f"{meta['d1']} 天内", f"{meta['d2']} 天内", "正常"]
    ws3.append(head3)
    _style(ws3, 1, len(head3), head_fill)
    places = sorted(res["by_place"], key=lambda p: (-res["by_place"][p]["live"], p))
    for i, p in enumerate(places, 2):
        v = res["by_place"][p]
        ws3.append([p, v["n"], v["live"], v["over"], v["d30"], v["d60"], v["ok"]])
    rl3 = len(places) + 1
    ws3.append(["合计", len(res["rows"]), len(res["live"]),
                sum(v["over"] for v in res["by_place"].values()),
                sum(v["d30"] for v in res["by_place"].values()),
                sum(v["d60"] for v in res["by_place"].values()),
                sum(v["ok"] for v in res["by_place"].values())])
    for r in range(1, rl3 + 2):
        for j in range(1, len(head3) + 1):
            ws3.cell(r, j).border = box
            if r == rl3 + 1:
                ws3.cell(r, j).font = Font(bold=True)
                ws3.cell(r, j).fill = green
    for j, w in enumerate([22, 8, 8, 9, 10, 10, 8], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))
    return len(res["rows"])


def build_alerts(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    green = PatternFill("solid", fgColor="E2EFDA")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)

    wb = Workbook()
    first = True
    for key, label, col in ITEMS:
        ws = wb.active if first else wb.create_sheet()
        first = False
        ws.title = f"{label}到期"[:31]
        head = ["序号", "设备编号", "设备名称", "类别", "使用地点", "登记证号",
                "状态", "到期项", "到期日", "剩余天数", "分档", "承办人", "处理情况"]
        ws.append([f"{label}到期提醒（基准日 {meta['today']}；{meta['d1']} 天内标黄、已超期标红）"])
        ws["A1"].font = Font(bold=True, size=12)
        ws.append([meta["note"]])
        ws.append(head)
        _style(ws, 3, len(head), head_fill)
        al = [a for a in res["alerts"] if a["item"] == key]
        r0 = 4
        for i, a in enumerate(al, 1):
            e = a["e"]
            extra = e["maint_unit"] if key == "maint" else (e["op_cert"] if key == "cert" else "")
            ws.append([i, e["code"], e["name"], e["cat"], e["place"], e["reg"], e["status"],
                       label + (f"（{extra}）" if extra else ""), fmt_d(a["date"]),
                       a["days"], a["bucket"], "", ""])
            r = r0 + i - 1
            f = red if a["bucket"] == "已超期" else yellow
            for j in range(1, len(head) + 1):
                ws.cell(r, j).border = box
                ws.cell(r, j).fill = f
        if not al:
            ws.append(["—"] * len(head))
            ws.cell(4, 1, f"没有 {label}在 {meta['d2']} 天内到期的在用设备")
            ws.merge_cells(start_row=4, start_column=1, end_row=4, end_column=len(head))
        tot = r0 + max(len(al), 1)
        b1, b2 = f"{meta['d1']} 天内", f"{meta['d2']} 天内"
        summ = (f"{len(al)} 项：已超期 {sum(1 for a in al if a['bucket'] == '已超期')}、"
                f"{b1} {sum(1 for a in al if a['bucket'] == b1)}、"
                f"{b2} {sum(1 for a in al if a['bucket'] == b2)}")
        ws.cell(tot, 1, "合计").font = Font(bold=True)
        ws.cell(tot, 3, summ).font = Font(bold=True)
        for j in range(1, len(head) + 1):
            ws.cell(tot, j).fill = green
            ws.cell(tot, j).border = box
        for j, w in enumerate([5, 14, 20, 18, 16, 20, 8, 22, 12, 10, 10, 10, 18], 1):
            ws.column_dimensions[get_column_letter(j)].width = w
        ws.freeze_panes = "C4"

    note = wb.create_sheet("说明")
    lines = [
        ("特种设备到期提醒", True),
        (f"基准日 {meta['today']}；分档：已超期（剩余天数 < 0）、{meta['d1']} 天内、"
         f"{meta['d2']} 天内、正常。天数用 --days1 / --days2 可改。", False),
        ("只提醒状态为「在用」的设备。停用、报废的设备不提醒，但都在台账「明细」里列出来了。", False),
        ("剩余天数 = 表里的到期日 − 基准日，只按日期算，不推算检验周期。", False),
        ("检验周期、年度检验的时点以当地监管部门和检验机构的要求为准；本表不判断周期长短对不对。", False),
        ("作业人员证到期同样提前提醒：证过期等于无证操作，和检验超期一样要停。", False),
        ("到期日前把「承办人」「处理情况」填上，下次跑的时候就能对着看谁还没办。", False),
    ]
    for i, (t, bold) in enumerate(lines, 1):
        c = note.cell(i, 1, t)
        if bold:
            c.font = Font(bold=True, size=13)
        note.merge_cells(start_row=i, start_column=1, end_row=i, end_column=8)
    note.column_dimensions["A"].width = 100

    wb.save(str(out))
    return len(res["alerts"])


def build_problems(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    green = PatternFill("solid", fgColor="E2EFDA")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)

    wb = Workbook()
    ws = wb.active
    ws.title = "异常清单"
    head = ["级别", "行号", "设备", "问题", "怎么改"]
    ws.append([f"特种设备台账异常清单（基准日 {meta['today']}）"])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append([f"✘ {sum(1 for p in res['problems'] if p['lv'] == '✘')} 条必须改　"
               f"⚠ {sum(1 for p in res['problems'] if p['lv'] == '⚠')} 条要留意"])
    ws.append(head)
    _style(ws, 3, len(head), head_fill)
    for i, p in enumerate(res["problems"], 4):
        ws.append([p["lv"], p["row"] or "", p["who"], p["what"], p["fix"]])
        f = red if p["lv"] == "✘" else yellow
        for j in range(1, len(head) + 1):
            ws.cell(i, j).border = box
            ws.cell(i, j).alignment = Alignment(vertical="top", wrap_text=True)
            ws.cell(i, j).fill = f
    r = 4 + len(res["problems"])
    if not res["problems"]:
        ws.cell(4, 1, "没发现问题。")
        ws.merge_cells(start_row=4, start_column=1, end_row=4, end_column=5)
        ws.cell(4, 1).fill = green
    for j, w in enumerate([6, 7, 22, 50, 56], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    wb.save(str(out))
    return len(res["problems"])


# ---------- 打印汇总 ----------

def build_summary(res, meta):
    st = res["stat"]
    print(f"\n设备 {len(res['rows'])} 台：在用 {len(res['live'])}、停用 {len(st['停用'])}、"
          f"报废 {len(st['报废'])}" + (f"、状态认不出 {len(st['?'])}" if st["?"] else ""))
    print(f"\n一、在用设备到期情况（基准日 {meta['today']}）")
    t = res["tally"]
    head = ["到期项", "已超期", f"{meta['d1']} 天内", f"{meta['d2']} 天内", "正常", "无日期"]
    rows = []
    for key, label, _ in ITEMS:
        rows.append([label] + [sum(1 for e in res["live"] if e[key + "_b"] == b)
                               for b in ("已超期", f"{meta['d1']} 天内", f"{meta['d2']} 天内", "正常", "无日期")])
    print_table(head, rows)
    print(f"  提醒共 {len(res['alerts'])} 项（同一台设备可能检验、维保、作业证同时到期）")
    inv = [e for e in res["live"] if e["inverted"]]
    if inv:
        print(f"  另有 {len(inv)} 台下次检验日期早于上次检验日期（"
              + "、".join(e["code"] for e in inv) + "），日期不可信，已列进异常清单，不进到期提醒")

    print(f"\n二、按类别")
    head2 = ["类别", "台数", "在用", "已超期", f"{meta['d1']} 天内", f"{meta['d2']} 天内", "正常"]
    rows2 = []
    for c in [c for c in CATS if c in res["by_cat"]] + [c for c in res["by_cat"] if c not in CATS]:
        v = res["by_cat"][c]
        rows2.append([SHORT.get(c, c) if c != "?" else "认不出", v["n"], v["live"],
                      v["over"], v["d30"], v["d60"], v["ok"]])
    if rows2:
        print_table(head2, rows2)

    print(f"\n三、数据检查：✘ {sum(1 for p in res['problems'] if p['lv'] == '✘')} 条，"
          f"⚠ {sum(1 for p in res['problems'] if p['lv'] == '⚠')} 条")
    for p in res["problems"][:8]:
        where = f"第 {p['row']} 行" if p["row"] else "汇总"
        print(f"  {p['lv']} {where}　{p['what']}")
    if len(res["problems"]) > 8:
        print(f"  （还有 {len(res['problems']) - 8} 条，见「异常清单.xlsx」）")
    if not res["problems"]:
        print("  没发现问题。")


# ---------- 命令 ----------

def load_ledger(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    sheets = open_book(f, None)
    pick = None
    if a.sheet:
        for name, rows in sheets:
            if name == a.sheet:
                pick = (name, rows)
                break
        if pick is None:
            raise hk.UserError(f"没有叫「{a.sheet}」的表；这个文件里有：{'、'.join(n for n, _ in sheets)}")
    else:
        best = (-1, None)
        for name, rows in sheets:
            _, _, sc = find_header(rows)
            if sc > best[0]:
                best = (sc, (name, rows))
        if best[0] < 0:
            raise hk.UserError("没找到特种设备台账：表头里要有「设备编号」或「设备名称」，"
                               "还要有「下次检验日期」或「上次检验日期」")
        pick = best[1]
    name, rows = pick
    hrow, cols, sc = find_header(rows)
    if hrow is None:
        raise hk.UserError(f"「{name}」里没找到表头：需要「设备编号 / 设备名称」和「下次检验日期」两列，"
                           "表头放在前几行，别合并单元格")
    return f, name, rows, hrow, cols


def cmd_ledger(a):
    today = parse_date(a.today) or date.today()
    d1, d2 = int(a.days1), int(a.days2)
    if d1 <= 0 or d2 <= d1:
        raise hk.UserError("--days1 要大于 0，--days2 要大于 --days1（默认 30 / 60）")
    f, sheet, rows, hrow, cols = load_ledger(a)
    equips = parse_equips(rows, hrow, cols)
    if not equips:
        raise hk.UserError(f"「{sheet}」里只有表头，没有设备；先跑 sample 看看表该怎么填")
    res = analyze(equips, today, d1, d2)

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    ledger = hk.new_path(out_dir / "特种设备台账.xlsx")
    alerts = hk.new_path(out_dir / "到期提醒.xlsx")
    bad = hk.new_path(out_dir / "异常清单.xlsx")
    meta = {"today": today.isoformat(), "d1": d1, "d2": d2,
            "note": f"数据来源：{f.name}（工作表「{sheet}」）；按 {today.isoformat()} 算，"
                    f"剩余天数 = 到期日 − 基准日；{d1} 天内标黄、已超期标红。"
                    f"检验周期以当地监管和检验机构要求为准。"}
    build_ledger(ledger, res, meta)
    build_alerts(alerts, res, meta)
    build_problems(bad, res, meta)

    print(f"读表：{f.name}（工作表「{sheet}」）")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(NAMES[r] for r in ORDER if r in cols))
    build_summary(res, meta)
    print("\n已生成：")
    print(f"  {ledger}")
    print("    3 张表：明细（逐台三个到期项和分档）、按类别、按地点")
    print(f"  {alerts}")
    print(f"    检验 / 维保 / 作业证三张提醒表 + 说明（已超期标红、{d1} 天内标黄）")
    print(f"  {bad}")
    print(f"    {len(res['problems'])} 条：✘ {sum(1 for p in res['problems'] if p['lv'] == '✘')} 必须改、"
          f"⚠ {sum(1 for p in res['problems'] if p['lv'] == '⚠')} 要留意、"
          f"· {sum(1 for p in res['problems'] if p['lv'] == '·')} 看一眼")
    print("\n改过台账再跑一次，同名文件不覆盖，会自动加 _2。")
    return 0


def cmd_check(a):
    print("内置例子自检（特种设备台账）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    def E(code, name, cat, status, last=None, nxt=None, result="", reg="", cert="", cert_end=None,
          maint_end=None):
        return {"row": 0, "code": code, "name": name, "cat": cat_of(cat),
                "cat_raw": cat, "place": "1 号厂房", "reg": reg or f"登-{code}",
                "last": date.fromisoformat(last) if last else None,
                "next": date.fromisoformat(nxt) if nxt else None,
                "result": result, "maint_unit": "某维保公司",
                "maint_end": date.fromisoformat(maint_end) if maint_end else None,
                "op_cert": cert, "cert_end": date.fromisoformat(cert_end) if cert_end else None,
                "status": status, "note": ""}

    today = date(2026, 12, 6)
    base = [
        E("G-001", "1 号蒸汽锅炉", "锅炉", "在用", "2026-01-10", "2026-12-31", "合格",
          cert="T-001", cert_end="2027-06-30", maint_end="2027-03-01"),
        E("Q-001", "桥式起重机", "起重机械", "在用", "2025-11-26", "2026-11-26", "合格",
          cert="T-002", cert_end="2027-05-01", maint_end="2027-02-01"),
        E("D-001", "1 号客梯", "电梯", "在用", "2026-11-20", "2027-11-20", "合格",
          cert="T-003", cert_end="2027-08-01", maint_end="2027-01-10"),
        E("Y-001", "储气罐", "压力容器", "停用", "2025-10-01", "2026-10-01", "合格",
          cert="T-004", cert_end="2026-10-01", maint_end="2026-10-01"),
    ]
    r = analyze(base, today, 30, 60)
    print("\n例子 1：剩余天数和分档（基准日 2026-12-06）")
    g = r["rows"][1] if r["rows"][0]["code"] == "G-001" else r["rows"][0]
    by = {e["code"]: e for e in r["rows"]}
    ok(by["G-001"]["insp_days"] == 25 and by["G-001"]["insp_b"] == "30 天内",
       f"锅炉下次检验 2026-12-31 → 剩 {by['G-001']['insp_days']} 天，分档「{by['G-001']['insp_b']}」"
       "（应 25 天 / 30 天内）")
    ok(by["Q-001"]["insp_days"] == -10 and by["Q-001"]["insp_b"] == "已超期",
       f"起重机下次检验 2026-11-26 → 剩 {by['Q-001']['insp_days']} 天，分档「{by['Q-001']['insp_b']}」"
       "（应 −10 天 / 已超期）")
    ok(by["D-001"]["insp_days"] == 349 and by["D-001"]["insp_b"] == "正常",
       f"客梯下次检验 2027-11-20 → 剩 {by['D-001']['insp_days']} 天，分档「{by['D-001']['insp_b']}」"
       "（应 349 天 / 正常）")

    print("\n例子 2：60 天边界（60 天含当天的算 60 天内）")
    r2 = analyze([E("G-002", "热水锅炉", "锅炉", "在用", nxt="2027-02-04", cert="T-1",
                    cert_end="2027-12-01")], today, 30, 60)
    ok(r2["rows"][0]["insp_days"] == 60 and r2["rows"][0]["insp_b"] == "60 天内",
       "2027-02-04 正好 60 天 → 分档「60 天内」（边界含）")
    r2b = analyze([E("G-003", "热水锅炉", "锅炉", "在用", nxt="2027-02-05", cert="T-1",
                     cert_end="2027-12-01")], today, 30, 60)
    ok(r2b["rows"][0]["insp_days"] == 61 and r2b["rows"][0]["insp_b"] == "正常",
       "2027-02-05 是 61 天 → 分档「正常」")
    r2c = analyze([E("G-004", "热水锅炉", "锅炉", "在用", nxt="2027-02-04", cert="T-1",
                     cert_end="2027-12-01")], today, 45, 60)
    ok(r2c["rows"][0]["insp_b"] == "60 天内" and r2c["rows"][0]["insp_days"] == 60,
       "--days1 45 时 60 天仍落在 60 天内（天数可参数）")

    print("\n例子 3：停用和报废不提醒，但仍列出")
    stop = [e for e in r["rows"] if e["status"] == "停用"][0]
    ok(stop["alert"] is False and stop["insp_b"] == "已超期",
       "停用的储气罐检验已超期 66 天：分档仍是「已超期」，但 alert=False")
    ok(not any(a["e"]["code"] == "Y-001" for a in r["alerts"]),
       "停用设备不出现在到期提醒里")
    ok(any(p["who"] == "Y-001" and p["lv"] == "✘" for p in r["problems"]) is False,
       "停用设备不报检验超期 ✘（停用状态只提示数据问题）")

    print("\n例子 4：校验项")
    bad = [
        E("G-009", "锅炉 A", "锅炉", "在用", "2026-01-01", "2026-06-01", "合格", reg="登-AAA",
          cert="T-1", cert_end="2027-01-01"),
        E("G-010", "锅炉 B", "锅炉", "在用", "2026-01-01", "2027-01-01", "合格", reg="登-AAA",
          cert="T-2", cert_end="2027-01-01"),
        E("G-011", "锅炉 C", "锅炉", "在用", "2026-10-01", "2026-03-01", "合格", reg="登-BBB",
          cert="T-3", cert_end="2027-01-01"),
        E("G-012", "锅炉 D", "锅炉", "在用", "2026-01-01", "2027-01-01", "不合格", reg="登-CCC",
          cert="T-4", cert_end="2027-01-01"),
        E("G-013", "锅炉 E", "锅炉", "在用", "2026-01-01", "2027-01-01", "合格", reg="登-DDD",
          cert="", cert_end=None),
    ]
    r3 = analyze(bad, today, 30, 60)
    ws = [p["what"] for p in r3["problems"]]
    ok(any("出现 2 次" in w for w in ws), "登记证号 登-AAA 重复 → 报 ⚠")
    ok(any("早于上次检验日期" in w for w in ws), "下次检验 2026-03-01 早于上次 2026-10-01 → 报 ✘")
    r4 = analyze([E("G-014", "设备 X", "蒸汽锅炉（承压）", "在用", "2026-01-01", "2027-01-01",
                    "合格", cert="T-5", cert_end="2027-01-01"),
                  E("G-015", "设备 Y", "中央空调", "在用", "2026-01-01", "2027-01-01",
                    "合格", cert="T-6", cert_end="2027-01-01")], today, 30, 60)
    ok(r4["rows"][0]["cat"] == "锅炉", "类别写「蒸汽锅炉（承压）」→ 认成锅炉")
    ok(any("类别认不出" in p["what"] and p["who"] == "G-015" for p in r4["problems"]),
       "类别写「中央空调」→ 报 ✘ 类别不在枚举")
    ok(any("在用但检验结论是不合格" in p["what"] for p in r3["problems"]),
       "在用 + 检验结论不合格 → 报 ✘")
    ok(any("缺作业人员证号" in p["what"] for p in r3["problems"]), "锅炉在用但没写作业证号 → 报 ⚠")

    print("\n例子 5：类别和状态的别名")
    ok(cat_of("场(厂)内专用机动车辆") == "场（厂）内专用机动车辆", "「场(厂)内专用机动车辆」→ 场车")
    ok(cat_of("叉车") == "场（厂）内专用机动车辆", "「叉车」→ 场车")
    ok(cat_of("桥式起重机") == "起重机械", "「桥式起重机」→ 起重机械")
    ok(cat_of("燃气管道") == "压力管道", "「燃气管道」→ 压力管道")
    ok(status_of("已报废") == "报废" and status_of("封存") == "停用" and status_of("使用中") == "在用",
       "状态别名：已报废→报废、封存→停用、使用中→在用")

    print("\n例子 6：按类别汇总")
    ok(r["by_cat"]["锅炉"]["n"] == 1 and r["by_cat"]["锅炉"]["live"] == 1,
       "按类别汇总：锅炉 1 台、在用 1 台")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：剩余天数、分档边界、停用不提醒、重号、日期倒挂、类别枚举、"
          "检验不合格、缺作业证、别名识别、按类别汇总都对。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    today = parse_date(a.today) or date.today()

    def d(n):
        return today + timedelta(days=int(n))

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "特种设备清单.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "特种设备清单.xlsx"
    out = hk.new_path(out)

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    wb = Workbook()
    ws = wb.active
    ws.title = "设备台账"
    ws["A1"] = "特种设备台账（示例，数字是编的，日期按今天往前/往后排）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["设备编号", "设备名称", "类别", "使用地点", "使用登记证号", "上次检验日期", "下次检验日期",
            "检验结论", "维保单位", "维保合同到期", "作业人员证号", "作业证到期", "状态", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    rows = [
        ("GL-001", "1 号蒸汽锅炉", "锅炉", "锅炉房", "锅-2019-001", d(-300), d(20), "合格",
         "华安机电", d(200), "T411001198801011234", d(90), "在用", "2 t/h"),
        ("GL-002", "2 号热水锅炉", "锅炉", "锅炉房", "锅-2016-002", d(-400), d(-10), "合格",
         "华安机电", d(-5), "T411001198802022345", d(300), "在用", "检验、维保都超期"),
        ("GL-003", "3 号备用锅炉", "锅炉", "锅炉房", "锅-2014-003", d(-900), d(400), "合格",
         "华安机电", d(400), "", "", "停用", "备用，停用状态不提醒"),
        ("YL-001", "1 号储气罐", "压力容器", "空压站", "容-2018-011", d(-330), d(45), "合格",
         "华安机电", d(120), "T411001198503033456", d(25), "在用", "1 m³"),
        ("YL-002", "2 号储气罐", "压力容器", "空压站", "容-2018-012", d(-900), d(-400), "合格",
         "华安机电", d(400), "", "", "停用", "停用状态不提醒"),
        ("YL-003", "反应釜", "压力容器", "一车间", "容-2017-013", d(-70), d(300), "不合格",
         "华安机电", d(60), "T411001198606044567", d(500), "在用", "在用但结论不合格"),
        ("GD-001", "蒸汽主管道", "压力管道", "厂区管廊", "管-2019-021", d(-200), d(180), "合格",
         "华安机电", d(90), "", "", "在用", "压力管道不设持证岗"),
        ("GD-002", "燃气管道", "压力管道", "厂区管廊", "管-2019-022", d(-310), d(55), "合格",
         "华安机电", d(240), "", "", "在用", "60 天内到期"),
        ("DT-001", "1 号客梯", "电梯", "办公楼", "梯-2020-031", d(-350), d(15), "合格",
         "迅捷电梯", d(30), "T411001199001055678", d(40), "在用", "检验 30 天内"),
        ("DT-002", "2 号客梯", "电梯", "办公楼", "梯-2020-032", d(-200), d(150), "合格",
         "迅捷电梯", d(10), "", "", "在用", "缺作业证（故意留的问题）"),
        ("DT-003", "1 号货梯", "电梯", "仓库", "梯-2012-033", d(-1200), None, "合格",
         "迅捷电梯", None, "", "", "报废", "已报废，不提醒"),
        ("QZ-001", "桥式起重机", "起重机械", "一车间", "起-2018-041", d(-370), d(-3), "合格",
         "远达起重", d(100), "T411001198707066789", d(-20), "在用", "检验、作业证都超期"),
        ("QZ-002", "电动葫芦", "起重机械", "二车间", "起-2018-042", d(-150), d(200), "合格",
         "远达起重", d(200), "T411001199208077890", d(700), "在用", "3 t"),
        ("QZ-003", "门式起重机", "起重机械", "露天堆场", "起-2017-043", d(-250), d(65), "合格",
         "远达起重", d(65), "T411001198909088901", d(65), "在用", "刚过 60 天档"),
        ("CC-001", "1 号叉车", "场（厂）内专用机动车辆", "仓库", "场-2020-051", d(-340), d(25), "合格",
         "厂内自维", d(60), "T411001199310099012", d(500), "在用", "3 t 柴油"),
        ("CC-002", "2 号叉车", "场（厂）内专用机动车辆", "二车间", "场-2020-052", d(-280), d(80), "合格",
         "厂内自维", d(10), "", "", "在用", "缺作业证（故意留的问题）"),
        ("KY-001", "观光索道", "客运索道", "后山", "索-2019-061", d(-180), d(200), "合格",
         "华安机电", d(200), "T411001198011100123", d(200), "在用", "景区载客"),
        ("YL-004", "摩天轮", "大型游乐设施", "厂前广场", "游-2021-071", d(-320), d(35), "合格",
         "华安机电", d(35), "T411001199512111234", d(35), "在用", "节假日运营"),
        ("GL-004", "4 号锅炉", "锅炉", "锅炉房", "锅-2019-001", d(-300), d(20), "合格",
         "华安机电", d(200), "T411001198801011234", d(90), "在用", "登记证号与 GL-001 重复（故意留的问题）"),
        ("YL-005", "缓冲罐", "压力容器", "空压站", "容-2021-014", d(-40), d(-100), "合格",
         "华安机电", d(200), "T411001199901121345", d(200), "在用", "下次检验早于上次（故意留的问题）"),
    ]
    for i, r in enumerate(rows, 4):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if isinstance(v, date):
                c.number_format = "yyyy-mm-dd"
    for j, w in enumerate([11, 20, 24, 12, 18, 13, 13, 10, 14, 13, 24, 12, 8, 30], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "B4"

    ws2 = wb.create_sheet("怎么填")
    tips = [
        ("特种设备台账怎么填", True),
        ("一行一台设备，列名照「设备台账」那张表；列的顺序随便，脚本按列名认。", False),
        ("类别只能写这 8 类：锅炉、压力容器、压力管道、电梯、起重机械、场（厂）内专用机动车辆、"
         "客运索道、大型游乐设施。写「叉车」「客梯」也能认出来。", False),
        ("状态只能写：在用、停用、报废。只有「在用」的才提醒，停用和报废不提醒但都会列在台账里。", False),
        ("下次检验日期、维保合同到期、作业证到期：照着证上的日期填，脚本只做减法，不推算检验周期。", False),
        ("检验结论写：合格 / 不合格。在用 + 不合格会被报成必须处理的问题。", False),
        ("压力管道一般不设持证作业人员岗，所以不要求填作业人员证号；其他 7 类在用设备都要填。", False),
    ]
    for i, (t, bold) in enumerate(tips, 1):
        c = ws2.cell(i, 1, t)
        if bold:
            c.font = Font(bold=True, size=13)
        ws2.merge_cells(start_row=i, start_column=1, end_row=i, end_column=8)
    ws2.column_dimensions["A"].width = 110

    wb.save(str(out))
    print(f"已存：{out}（两张表：设备台账 20 台、怎么填）")
    print("故意留的问题：")
    print("  1. GL-004 的使用登记证号和 GL-001 重复")
    print("  2. YL-005 的下次检验日期早于上次检验日期")
    print("  3. YL-003 在用但检验结论是不合格")
    print("  4. DT-002、CC-002 在用但没写作业人员证号")
    print("  5. GL-001 检验 20 天后到期、DT-001 检验 15 天后到期（30 天内档）")
    print("  6. GL-002、QZ-001 检验已超期（GL-002 的维保也超期，QZ-001 的作业证也过期）")
    print("\n接着跑：ledger 特种设备清单.xlsx，再跑 check（内置例子自检）。")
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
    print("只用 openpyxl 和标准库（datetime 算日期），不需要 pandas、numpy。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="se.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("ledger", help="出特种设备台账、到期提醒、异常清单三个 Excel")
    c.add_argument("file", help="设备台账文件（xlsx/csv）")
    c.add_argument("--sheet", help="台账在 Excel 的第几张表")
    c.add_argument("--days1", type=int, default=DAY1, help="第一档提醒天数，默认 30")
    c.add_argument("--days2", type=int, default=DAY2, help="第二档提醒天数，默认 60")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c.add_argument("--today", help="按哪天算剩余天数（默认今天）")

    c = s.add_parser("check", help="内置小例子自检：剩余天数、分档、停用不提醒、校验项")
    c.add_argument("--today", help="保留参数（自检固定用 2026-12-06）")

    c = s.add_parser("sample", help="造示例台账（20 台，含 5 处故意留的问题）")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    c.add_argument("--today", help="示例日期按哪天排（默认今天）")
    return hk.run(p, {"ledger": cmd_ledger, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
