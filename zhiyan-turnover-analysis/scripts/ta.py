"""离职分析：读花名册（工号、姓名、部门、岗位、职级、入职日、离职日、离职类型、离职原因、司龄），
按期初/期末平均人数算整体和部门离职率、主动/被动离职占比、平均在职时长、新人 90 天内流失率、
离职原因和司龄分布、月度趋势，出离职分析 Excel 和预警清单。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import re
import sys
import unicodedata
from collections import Counter
from datetime import date, datetime, timedelta
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("离职分析只按花名册上的入职日、离职日和原因算：离职日按最后在职日处理（当天仍在册），"
            "主动/被动按「离职类型」列分，原因按原话归类；离职面谈、绩效、薪酬和编制数据要另看，"
            "不能只凭一张表下结论。")

NEW_HIRE_DAYS = 90   # 新人流失：入职 90 天内离职
BIG_DEPT_RATE = 0.20  # 部门离职率预警线
TOP_REASON = 0.40     # 单一原因占比预警线

ALIASES = {
    "no": ("工号", "员工编号", "员工号", "人员编号", "编号", "员工id", "工号id"),
    "name": ("姓名", "名字", "员工姓名", "人员姓名", "员工"),
    "dept": ("部门", "所属部门", "部门名称", "事业部", "中心", "科室", "单位"),
    "post": ("岗位", "职位", "职务", "工种", "岗位名称"),
    "level": ("职级", "级别", "职等", "层级", "岗位职级"),
    "hire": ("入职日", "入职日期", "入司日", "入司日期", "到岗日", "到岗日期", "参加工作日", "开始日期"),
    "leave": ("离职日", "离职日期", "离司日", "离司日期", "最后工作日", "最后在职日", "退出日期", "离职时间"),
    "rtype": ("离职类型", "离职方式", "离职性质", "辞职类型", "是否主动", "主动被动"),
    "reason": ("离职原因", "原因", "辞职原因", "离开原因", "离职理由", "原因分类"),
    "tenure": ("司龄", "工龄", "在职年限", "司龄年", "本单位工龄"),
}
ROLE_ORDER = ["no", "name", "dept", "post", "level", "hire", "leave", "rtype", "reason", "tenure"]
ROLE_NAME = {
    "no": "工号", "name": "姓名", "dept": "部门", "post": "岗位", "level": "职级",
    "hire": "入职日", "leave": "离职日", "rtype": "离职类型", "reason": "离职原因", "tenure": "司龄",
}
DATE_FIELDS = {"hire": "入职日", "leave": "离职日"}

REASON_GROUPS = (
    ("薪资", ("薪", "工资", "待遇", "收入", "报酬", "涨薪")),
    ("发展", ("发展", "晋升", "职业", "成长", "学习", "前途", "平台", "转岗", "轮岗")),
    ("家庭", ("家庭", "家人", "回老家", "异地", "照顾", "结婚", "生育", "带娃", "父母")),
    ("管理", ("管理", "领导", "主管", "班组长", "上级", "同事", "氛围", "文化", "制度", "合不来", "人际")),
    ("绩效", ("绩效", "考核", "未达标", "不合格", "不胜任", "达不到")),
    ("健康", ("健康", "身体", "生病", "疾病")),
    ("通勤", ("通勤", "上班远", "距离", "交通", "班车")),
    ("深造", ("深造", "读书", "考研", "留学", "上学")),
)

TENURE_BUCKETS = ((0, 1, "1 年以内"), (1, 3, "1–3 年"), (3, 5, "3–5 年"),
                  (5, 10, "5–10 年"), (10, 999, "10 年以上"))

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
EXCEL_EPOCH = date(1899, 12, 30)


# ---------- 表头 ----------

def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def detect_columns(headers, aliases=None, order=None):
    aliases = aliases or ALIASES
    order = order or ROLE_ORDER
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


def score_roster(cols):
    return (5 if "hire" in cols else 0) + (4 if "leave" in cols else 0) \
        + (3 if "name" in cols else 0) + (2 if "dept" in cols else 0) + len(cols)


def find_header(rows):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r)
        sc = score_roster(cols)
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
                out.append((name, rows[:20000]))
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
    s = str(v).strip().replace(",", "").replace("，", "").replace("　", "")
    s = s.replace("年", "").replace("个月", "/12").replace("月", "")
    if "/12" in s:
        try:
            return float(s.split("/12")[0]) / 12
        except ValueError:
            return None
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--", "待定"):
        return None
    return None if not re.fullmatch(r"[+-]?\d+(?:\.\d+)?", s) else float(s)


def fmt_d(d):
    return "" if d is None else d.isoformat()


def pct(x):
    return "—" if x is None else f"{x * 100:.1f}%"


# ---------- 解析 ----------

def parse_roster(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        name = str(g("name") or "").strip()
        no = str(g("no") or "").strip()
        if no in ("合计", "小计", "总计") or name in ("合计", "小计", "总计"):
            continue
        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        rec = {"row": i + 1, "no": no, "name": name, "bad": []}
        rec["dept"] = str(g("dept") or "").strip() or "未填部门"
        rec["post"] = str(g("post") or "").strip()
        rec["level"] = str(g("level") or "").strip()
        rec["rtype"] = str(g("rtype") or "").strip()
        rec["reason"] = str(g("reason") or "").strip()
        for role, label in DATE_FIELDS.items():
            v = g(role)
            rec[role] = parse_date(v)
            raw = str(v if v is not None else "").strip()
            if raw and rec[role] is None:
                rec["bad"].append((role, raw))
        ten = to_num(g("tenure"))
        rec["tenure"] = ten if ten is not None and ten >= 0 else None
        rec["valid"] = rec["hire"] is not None and (rec["leave"] is None or rec["leave"] >= rec["hire"])
        out.append(rec)
    return out


def load_headcount(f, sheet=None):
    """可选的各部门期初/期末在册人数；返回 {"dept": {部门: {"begin":x,"end":y}}, "total": {...}}"""
    books = open_book(f, sheet)
    aliases = {"dept": ("部门", "部门名称", "单位", "事业部"),
               "begin": ("期初", "期初人数", "年初人数", "年初", "期初在册"),
               "end": ("期末", "期末人数", "年末人数", "年末", "期末在册")}
    best = (-1, None, {}, None)
    for name, rows in books:
        for i, r in enumerate(rows[:15]):
            cols = detect_columns(r, aliases, ["dept", "begin", "end"])
            sc = (4 if "dept" in cols else 0) + (3 if "begin" in cols else 0) + (3 if "end" in cols else 0) + len(cols)
            if sc > best[0]:
                best = (sc, name, cols, i)
    _, name, cols, hrow = best
    if "dept" not in cols or ("begin" not in cols and "end" not in cols):
        raise hk.UserError("在册人数表要认得出「部门」和「期初人数 / 期末人数」列")
    rows = dict(books)[name]
    res = {"dept": {}, "total": {"begin": None, "end": None}}
    for r in rows[hrow + 1:]:
        def g(role):
            j = cols.get(role)
            return r[j] if j is not None and j < len(r) else None
        d = str(g("dept") or "").strip()
        if not d:
            continue
        b, e = to_num(g("begin")), to_num(g("end"))
        if d in ("合计", "总计", "全部", "全公司"):
            res["total"] = {"begin": b, "end": e}
        else:
            res["dept"][d] = {"begin": b, "end": e}
    return res


def role_kind(s):
    t = norm(s)
    if not t:
        return ""
    if any(k in t for k in ("被动", "辞退", "裁员", "开除", "解雇", "劝退", "合同到期",
                            "退休", "公司原因", "协商解除", "优化")):
        return "被动"
    if any(k in t for k in ("主动", "辞职", "自离", "个人原因", "自行", "自愿")):
        return "主动"
    return "未分类"


def reason_group(s):
    t = norm(s)
    if not t:
        return "未填"
    for name, keys in REASON_GROUPS:
        if any(k in t for k in keys):
            return name
    return str(s).strip()


def tenure_of(r):
    if r.get("tenure") is not None:
        return r["tenure"]
    if r.get("hire") and r.get("leave"):
        return max((r["leave"] - r["hire"]).days, 0) / 365.0
    return None


def in_service(r, d):
    return r["hire"] is not None and r["hire"] <= d and (r["leave"] is None or r["leave"] >= d)


# ---------- 计算 ----------

def analyze(recs, start, end, head=None):
    live = [r for r in recs if r.get("valid", True) and r["hire"] is not None
            and (r["leave"] is None or r["leave"] >= r["hire"])]
    begin = sum(1 for r in live if in_service(r, start))
    end_n = sum(1 for r in live if in_service(r, end))
    basis = "平均"
    if head:
        hb = (head.get("total") or {}).get("begin")
        he = (head.get("total") or {}).get("end")
        if hb is not None:
            begin = int(hb)
        if he is not None:
            end_n = int(he)
        basis = "平均" if (hb is not None and he is not None) else ("期末" if he is not None else "期初")
    avg = (begin + end_n) / 2 if basis == "平均" else (end_n if basis == "期末" else begin)

    leavers = [r for r in live if r["leave"] and start <= r["leave"] <= end]
    hires = [r for r in live if r["hire"] and start <= r["hire"] <= end]
    types = Counter(role_kind(r["rtype"]) for r in leavers)
    active, passive = types.get("主动", 0), types.get("被动", 0)
    unknown = len(leavers) - active - passive

    rate = len(leavers) / avg if avg > 0 else None
    rate_begin = len(leavers) / begin if begin > 0 else None
    active_rate = active / avg if avg > 0 else None

    tens = [(r, tenure_of(r)) for r in leavers]
    tens = [(r, t) for r, t in tens if t is not None]
    avg_tenure = (sum(t for _, t in tens) / len(tens)) if tens else None

    new_hires = len(hires)
    new_leavers = [r for r in leavers if r["hire"] >= start
                   and (r["leave"] - r["hire"]).days <= NEW_HIRE_DAYS]
    new_rate = (len(new_leavers) / new_hires) if new_hires else None

    # 部门
    dept_names = sorted({r["dept"] for r in live} | set((head or {}).get("dept", {})))
    depts = []
    for d in dept_names:
        rows = [r for r in live if r["dept"] == d]
        hd = ((head or {}).get("dept") or {}).get(d)
        db = sum(1 for r in rows if in_service(r, start))
        de = sum(1 for r in rows if in_service(r, end))
        dbasis = "平均"
        if hd:
            if hd.get("begin") is not None:
                db = int(hd["begin"])
            if hd.get("end") is not None:
                de = int(hd["end"])
            if hd.get("begin") is None or hd.get("end") is None:
                dbasis = "期末" if hd.get("end") is not None else "期初"
        dleavers = [r for r in rows if r["leave"] and start <= r["leave"] <= end]
        dtypes = Counter(role_kind(r["rtype"]) for r in dleavers)
        davg = (db + de) / 2 if dbasis == "平均" else (de if dbasis == "期末" else db)
        dt = [tenure_of(r) for r in dleavers]
        dt = [x for x in dt if x is not None]
        depts.append({
            "dept": d, "begin": db, "end": de, "avg": davg, "basis": dbasis,
            "hires": sum(1 for r in rows if r["hire"] and start <= r["hire"] <= end),
            "leavers": len(dleavers), "active": dtypes.get("主动", 0), "passive": dtypes.get("被动", 0),
            "rate": (len(dleavers) / davg) if davg > 0 else None,
            "avg_tenure": (sum(dt) / len(dt)) if dt else None,
        })
    depts.sort(key=lambda x: (-(x["rate"] if x["rate"] is not None else -1), -x["leavers"], x["dept"]))

    # 原因
    rc = Counter(reason_group(r["reason"]) for r in leavers)
    reasons, cum = [], 0
    for name, n in rc.most_common():
        share = n / len(leavers) if leavers else 0
        cum += share
        reasons.append({"name": name, "n": n, "share": share, "cum": cum})

    # 司龄分布
    buckets = []
    for lo, hi, label in TENURE_BUCKETS:
        n = sum(1 for _, t in tens if lo <= t < hi)
        buckets.append({"label": label, "n": n, "share": (n / len(tens)) if tens else 0})

    # 月度
    months = []
    y, m = start.year, start.month
    while (y, m) <= (end.year, end.month):
        mstart = max(start, date(y, m, 1))
        nxt = date(y + (m == 12), 1 if m == 12 else m + 1, 1)
        mend = min(end, nxt - timedelta(days=1))
        mb = sum(1 for r in live if in_service(r, mstart))
        me = sum(1 for r in live if in_service(r, mend))
        ml = [r for r in leavers if mstart <= r["leave"] <= mend]
        mt = Counter(role_kind(r["rtype"]) for r in ml)
        months.append({
            "ym": f"{y}-{m:02d}", "begin": mb, "end": me, "avg": (mb + me) / 2,
            "leavers": len(ml), "rate": (len(ml) / ((mb + me) / 2)) if (mb + me) else None,
            "active": mt.get("主动", 0), "passive": mt.get("被动", 0),
        })
        y, m = (y + 1, 1) if m == 12 else (y, m + 1)

    leaver_rows = []
    for r in sorted(leavers, key=lambda x: x["leave"]):
        t = tenure_of(r)
        leaver_rows.append({
            "no": r["no"], "name": r["name"], "dept": r["dept"], "post": r["post"], "level": r["level"],
            "hire": r["hire"], "leave": r["leave"],
            "days": (r["leave"] - r["hire"]).days if r["hire"] else None,
            "tenure": t, "kind": role_kind(r["rtype"]) or "未分类", "reason": reason_group(r["reason"]),
            "reason_raw": r["reason"],
            "new": r["hire"] >= start and (r["leave"] - r["hire"]).days <= NEW_HIRE_DAYS,
        })

    st = {
        "start": start, "end": end, "count": len(recs), "valid": len(live),
        "begin": begin, "end_n": end_n, "avg": avg, "basis": basis,
        "hires": len(hires), "leavers": len(leavers),
        "active": active, "passive": passive, "unknown": unknown,
        "rate": rate, "rate_begin": rate_begin, "active_rate": active_rate,
        "avg_tenure": avg_tenure, "tenure_n": len(tens),
        "new_hires": new_hires, "new_leavers": len(new_leavers), "new_rate": new_rate,
        "depts": depts, "reasons": reasons, "buckets": buckets, "months": months,
        "leaver_rows": leaver_rows,
    }
    st["alerts"] = build_alerts(st)
    return st


def build_alerts(st):
    out = []
    for d in st["depts"]:
        if d["rate"] is not None and d["leavers"] >= 2 and d["rate"] >= BIG_DEPT_RATE and (
                st["rate"] is None or d["rate"] >= st["rate"] * 1.2):
            out.append({"level": "⚠", "obj": d["dept"],
                        "issue": f"离职率 {pct(d['rate'])}（全公司 {pct(st['rate'])}），离职 {d['leavers']} 人",
                        "advice": "找这位部门负责人对一下离职面谈记录，看是薪酬、带人方式还是编制问题"})
    if st["new_rate"] is not None and st["new_rate"] >= BIG_DEPT_RATE:
        out.append({"level": "⚠", "obj": "新人",
                    "issue": f"入职 90 天内流失 {st['new_leavers']}/{st['new_hires']} = {pct(st['new_rate'])}",
                    "advice": "把招聘承诺、带教人和前两周的安排核一遍，新人期流失最贵"})
    if st["reasons"] and st["leavers"] >= 3 and st["reasons"][0]["share"] >= TOP_REASON:
        r = st["reasons"][0]
        out.append({"level": "⚠", "obj": f"原因·{r['name']}",
                    "issue": f"{r['n']} 人，占离职 {pct(r['share'])}，原因集中",
                    "advice": "占比过四成说明不是个别人问题，先做同岗位薪酬和晋升通道的对标"})
    if st["leavers"] >= 4:
        peak = max(st["months"], key=lambda x: x["leavers"])
        avg_m = st["leavers"] / max(len(st["months"]), 1)
        if peak["leavers"] >= max(2, avg_m * 2):
            out.append({"level": "·", "obj": f"{peak['ym']}",
                        "issue": f"当月离职 {peak['leavers']} 人，是月均 {avg_m:.1f} 人的 {peak['leavers'] / avg_m:.1f} 倍",
                        "advice": "看是不是集中在某个部门或某次组织调整之后，单独复盘那一个月"})
    short = next((b for b in st["buckets"] if b["label"] == "1 年以内"), None)
    if short and st["tenure_n"] >= 4 and short["share"] >= 0.4:
        out.append({"level": "·", "obj": "司龄",
                    "issue": f"1 年以内离职 {short['n']} 人，占离职 {pct(short['share'])}",
                    "advice": "短司龄流失多半在招聘和带教，先查试用期管理"})
    if st["leavers"] and st["active"] / st["leavers"] >= 0.7:
        out.append({"level": "·", "obj": "主动离职",
                    "issue": f"主动离职 {st['active']}/{st['leavers']} = {pct(st['active'] / st['leavers'])}",
                    "advice": "主动为主，留人比补人更要紧；先看薪酬分位和关键岗位备份"})
    return out


# ---------- 数据检查 ----------

def validate(recs):
    issues = []

    def add(level, who, row, what, fix):
        issues.append({"level": level, "who": who, "row": row, "what": what, "fix": fix})

    seen = {}
    for r in recs:
        who = r["name"] or r["no"] or f"第 {r['row']} 行"
        if r["hire"] is None:
            raw = next((v for k, v in r["bad"] if k == "hire"), "")
            add("✘", who, r["row"],
                f"入职日{'认不出「' + raw + '」' if raw else '空着'}，这条没法算在册和司龄",
                "补成 2026-01-05 这样的日期；日期不确定就先空着，别乱填")
        if r["leave"] is not None and r["hire"] is not None and r["leave"] < r["hire"]:
            add("✘", who, r["row"],
                f"入职日 {fmt_d(r['hire'])} 晚于离职日 {fmt_d(r['leave'])}（日期倒挂）",
                "核对两个日期；这一条不会进任何统计，改对再跑")
        if r["leave"] is not None and not r["reason"]:
            add("⚠", who, r["row"], f"离职日 {fmt_d(r['leave'])} 填了，离职原因空着",
                "补原因（薪资、发展、家庭、管理、健康、其他），原因分布才完整")
        if r["reason"] and r["leave"] is None:
            add("⚠", who, r["row"], f"填了离职原因「{r['reason']}」，却没填离职日",
                "补离职日；在职的人不要填原因")
        if r["rtype"] and r["leave"] is None:
            add("⚠", who, r["row"], f"填了离职类型「{r['rtype']}」，却没填离职日",
                "补离职日；在职的人离职类型留空")
        if r["rtype"] and role_kind(r["rtype"]) == "未分类":
            add("⚠", who, r["row"], f"离职类型「{r['rtype']}」认不出主动还是被动",
                "写「主动」或「被动」；写「辞职」「辞退」也认")
        if r["leave"] and r["hire"] and r["tenure"] is not None:
            calc = (r["leave"] - r["hire"]).days / 365.0
            if abs(calc - r["tenure"]) > 0.5:
                add("·", who, r["row"],
                    f"司龄写 {r['tenure']:.1f} 年，按入职/离职日算是 {calc:.1f} 年",
                    "有司龄列就按司龄列算；两个数差太多先核对入职日是不是记错了")
        if r["no"]:
            seen.setdefault(norm(r["no"]), {"raw": r["no"], "rows": []})["rows"].append(r["row"])
    for key, v in seen.items():
        if len(v["rows"]) > 1:
            add("⚠", v["raw"], v["rows"][0],
                f"工号重复，出现在第 {'、'.join(str(x) for x in v['rows'])} 行",
                "同一个人只留一行；真有两个同工号的人，先把工号区分开")
    return issues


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
        print("  ".join(pad(v, widths[i], right=(i > 0 and re.fullmatch(r"-?[\d,.]+%?", str(v))))
                       for i, v in enumerate(r)))


# ---------- Excel ----------

def _style_sheet(ws, widths, freeze="A2"):
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    for c in ws[1]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center", vertical="center")
    ws.freeze_panes = freeze


def write_xlsx(out, st, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill

    wb = Workbook()
    ws = wb.active
    ws.title = "总览"
    ws["A1"] = f"离职分析（{st['start'].isoformat()} 至 {st['end'].isoformat()}）"
    ws["A1"].font = Font(bold=True, size=13)
    ws["A2"] = meta
    ws["A2"].font = Font(size=9, color="666666")
    ws.append([])
    ws.append(["指标", "数值", "怎么算的"])
    for c in ws[4]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
    rows = [
        ("期初在册", f"{st['begin']} 人", f"入职日 ≤ {st['start']} 且（未离职或离职日 ≥ 期初），离职日按最后在职日算"),
        ("期末在册", f"{st['end_n']} 人", f"入职日 ≤ {st['end']} 且（未离职或离职日 ≥ 期末）"),
        ("平均人数", f"{st['avg']:.1f} 人",
         "(期初 + 期末) ÷ 2" if st["basis"] == "平均" else f"只有在册{st['basis']}数，直接用 {st['avg']:.0f} 人"),
        ("期间入职", f"{st['hires']} 人", "入职日落在期间内"),
        ("期间离职", f"{st['leavers']} 人", "离职日落在期间内（含主动、被动）"),
        ("  主动离职", f"{st['active']} 人", "离职类型含 主动/辞职/个人原因"),
        ("  被动离职", f"{st['passive']} 人", "含 辞退/裁员/合同到期/退休/协商解除"),
        ("  未分类", f"{st['unknown']} 人", "离职类型空着或认不出"),
        ("年离职率（平均口径）", pct(st["rate"]), f"{st['leavers']} ÷ 平均 {st['avg']:.1f}，本表主口径"),
        ("年离职率（期初口径）", pct(st["rate_begin"]), f"{st['leavers']} ÷ 期初 {st['begin']}，跟同行对比时问清对方用哪个口径"),
        ("主动离职率", pct(st["active_rate"]), f"{st['active']} ÷ 平均 {st['avg']:.1f}"),
        ("平均在职时长", "—" if st["avg_tenure"] is None else f"{st['avg_tenure']:.1f} 年",
         f"{st['tenure_n']} 位离职人员；有司龄列用司龄，没有按（离职日 − 入职日）÷ 365 算"),
        ("新人 90 天内流失率", pct(st["new_rate"]),
         f"入职 90 天内离职 {st['new_leavers']} 人 ÷ 期间入职 {st['new_hires']} 人"),
    ]
    for r in rows:
        ws.append(list(r))
    from openpyxl.styles import Alignment
    from openpyxl.utils import get_column_letter
    for j, w in enumerate([24, 14, 90], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    for c in ws[4]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center", vertical="center")
    ws["A2"].alignment = Alignment(wrap_text=True)
    ws.freeze_panes = "A5"

    ws = wb.create_sheet("按部门")
    ws.append(["部门", "期初", "期末", "平均人数", "口径", "入职", "离职", "主动", "被动", "离职率", "平均在职(年)"])
    for d in st["depts"]:
        ws.append([d["dept"], d["begin"], d["end"], d["avg"], d["basis"], d["hires"],
                   d["leavers"], d["active"], d["passive"], d["rate"], d["avg_tenure"]])
    for i, d in enumerate(st["depts"], 2):
        ws.cell(i, 10).number_format = "0.0%"
        ws.cell(i, 11).number_format = "0.0"
        if d["rate"] is not None and d["rate"] >= BIG_DEPT_RATE:
            ws.cell(i, 10).fill = PatternFill("solid", fgColor="FFC7CE")
        elif d["rate"] is not None and st["rate"] and d["rate"] >= st["rate"] * 1.3:
            ws.cell(i, 10).fill = PatternFill("solid", fgColor="FFEB9C")
    ws.append([])
    ws.append(["部门离职率 = 部门离职人数 ÷ 部门平均人数；只有期末数的部门按期末口径算，"
               "口径列写「期末」，跟别的部门比时注意"])
    _style_sheet(ws, [16, 8, 8, 10, 8, 8, 8, 8, 8, 10, 12])

    ws = wb.create_sheet("原因分布")
    ws.append(["离职原因", "人数", "占比", "累计占比"])
    for r in st["reasons"]:
        ws.append([r["name"], r["n"], r["share"], r["cum"]])
    for i in range(2, len(st["reasons"]) + 2):
        ws.cell(i, 3).number_format = "0.0%"
        ws.cell(i, 4).number_format = "0.0%"
    ws.append([])
    ws.append(["原因按原话归类：薪资/薪酬/工资/待遇/收入 → 薪资；发展/晋升/职业/成长 → 发展；"
               "家庭/家人/异地/照顾 → 家庭；其余按原话保留。按人数从多到少排，累计过 80% 的几项就是要先解决的"])
    _style_sheet(ws, [16, 8, 10, 12])

    ws = wb.create_sheet("司龄分布")
    ws.append(["在职时长（离职时）", "人数", "占比"])
    for b in st["buckets"]:
        ws.append([b["label"], b["n"], b["share"]])
    for i in range(2, len(st["buckets"]) + 2):
        ws.cell(i, 3).number_format = "0.0%"
    _style_sheet(ws, [18, 8, 10])

    ws = wb.create_sheet("月度趋势")
    ws.append(["月份", "期初", "期末", "平均", "离职", "离职率", "主动", "被动"])
    for m in st["months"]:
        ws.append([m["ym"], m["begin"], m["end"], m["avg"], m["leavers"], m["rate"], m["active"], m["passive"]])
    for i in range(2, len(st["months"]) + 2):
        ws.cell(i, 6).number_format = "0.0%"
    _style_sheet(ws, [10, 8, 8, 8, 8, 10, 8, 8])

    ws = wb.create_sheet("离职明细")
    ws.append(["工号", "姓名", "部门", "岗位", "职级", "入职日", "离职日", "在职天数",
               "司龄(年)", "类型", "原因", "原因原话", "新人90天内"])
    for r in st["leaver_rows"]:
        ws.append([r["no"], r["name"], r["dept"], r["post"], r["level"],
                   r["hire"], r["leave"], r["days"], r["tenure"], r["kind"],
                   r["reason"], r["reason_raw"], "是" if r["new"] else ""])
    for i, r in enumerate(st["leaver_rows"], 2):
        for j in (6, 7):
            ws.cell(i, j).number_format = "yyyy-mm-dd"
        ws.cell(i, 9).number_format = "0.0"
        if r["new"]:
            ws.cell(i, 13).fill = PatternFill("solid", fgColor="FFC7CE")
    _style_sheet(ws, [10, 10, 14, 14, 8, 11, 11, 9, 9, 8, 12, 20, 11])

    ws = wb.create_sheet("预警清单")
    ws.append(["级别", "对象", "问题", "建议"])
    for a in st["alerts"]:
        ws.append([a["level"], a["obj"], a["issue"], a["advice"]])
    if not st["alerts"]:
        ws.append(["·", "—", "没有触发预警线", "按季度看一次趋势就行"])
    _style_sheet(ws, [6, 16, 46, 56])

    wb.save(str(out))


# ---------- 命令 ----------

def period_of(a, default_year=None):
    if getattr(a, "start", None) or getattr(a, "end", None):
        y = getattr(a, "year", None) or default_year or date.today().year
        start = parse_date(a.start) if getattr(a, "start", None) else date(y, 1, 1)
        end = parse_date(a.end) if getattr(a, "end", None) else date(start.year, 12, 31)
        if start is None or end is None:
            raise hk.UserError("--start / --end 要写成 2026-01-01 这样的日期")
        if start > end:
            raise hk.UserError("期间开始日晚于结束日，检查一下 --start / --end")
        return start, end
    y = getattr(a, "year", None) or default_year or date.today().year
    return date(int(y), 1, 1), date(int(y), 12, 31)


def pick_sheet(books):
    best = (-1, None, None, {})
    for name, rows in books:
        hrow, cols = find_header(rows)
        sc = score_roster(cols)
        if sc > best[0]:
            best = (sc, name, hrow, cols)
    return best[1], best[2], best[3]


def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    books = open_book(f, a.sheet)
    name, hrow, cols = pick_sheet(books)
    if hrow is None or "hire" not in cols:
        raise hk.UserError("认不出花名册表头：至少要有「入职日」，建议再加姓名、部门、离职日、离职原因")
    rows = dict(books)[name]
    recs = parse_roster(rows, hrow, cols)
    head = load_headcount(hk.need_file(a.headcount, ".xlsx", ".xlsm", ".csv")) if getattr(a, "headcount", None) else None
    start, end = period_of(a)
    return f, name, cols, recs, head, start, end


def cmd_analyze(a):
    f, name, cols, recs, head, start, end = load(a)
    st = analyze(recs, start, end, head)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(out_dir / "离职分析.xlsx")
    src = f"，在册人数来自 {Path(a.headcount).name}" if head else ""
    meta = (f"数据来源：{f.name}（工作表「{name}」）{src}；期间 {start.isoformat()} 至 {end.isoformat()}，"
            f"共 {st['count']} 行、有效 {st['valid']} 条。离职日按最后在职日算，当天仍在册。")
    write_xlsx(xls, st, meta)

    print(f"读表：{f.name}（工作表「{name}」）　{st['count']} 行，有效 {st['valid']} 条"
          + (f"　在册人数：{Path(a.headcount).name}" if head else ""))
    print(f"期间 {start.isoformat()} 至 {end.isoformat()}")
    print(f"认出 " + str(len(cols)) + " 列：" + "、".join(ROLE_NAME[r] for r in ROLE_ORDER if r in cols))

    print(f"\n一、人数（{st['basis']}口径）")
    print(f"  期初 {st['begin']} 人，期末 {st['end_n']} 人，平均 {st['avg']:.1f} 人")
    print(f"  入职 {st['hires']} 人，离职 {st['leavers']} 人"
          f"（主动 {st['active']}、被动 {st['passive']}"
          + (f"、未分类 {st['unknown']}" if st["unknown"] else "") + "）")

    print("\n二、离职率")
    print(f"  年离职率 {pct(st['rate'])} = 离职 {st['leavers']} ÷ 平均 {st['avg']:.1f}（主口径）")
    print(f"  按期初口径 {pct(st['rate_begin'])} = {st['leavers']} ÷ {st['begin']}；跟外部对比前先问清对方用哪个口径")
    print(f"  主动离职率 {pct(st['active_rate'])} = 主动 {st['active']} ÷ 平均 {st['avg']:.1f}")

    print("\n三、按部门（按离职率从高到低）")
    rows = [[d["dept"], d["begin"], d["end"], f"{d['avg']:.1f}", d["basis"], d["leavers"],
             pct(d["rate"]), "—" if d["avg_tenure"] is None else f"{d['avg_tenure']:.1f}"]
            for d in st["depts"]]
    if rows:
        print_table(["部门", "期初", "期末", "平均", "口径", "离职", "离职率", "平均司龄"], rows)
    else:
        print("  没有部门数据")

    print("\n四、离职原因分布")
    for r in st["reasons"]:
        print(f"  {r['name']:<6} {r['n']:>3} 人  {pct(r['share'])}  累计 {pct(r['cum'])}")
    if not st["reasons"]:
        print("  期间没有离职记录")

    print("\n五、在职时长")
    if st["avg_tenure"] is not None:
        print(f"  离职 {st['tenure_n']} 人平均在职 {st['avg_tenure']:.1f} 年")
    for b in st["buckets"]:
        if b["n"]:
            print(f"  {b['label']:<10} {b['n']:>3} 人  {pct(b['share'])}")
    if st["new_rate"] is not None:
        print(f"  新人 90 天内流失：{st['new_leavers']} ÷ {st['new_hires']} = {pct(st['new_rate'])}")

    print("\n六、月度趋势")
    if st["months"]:
        peak = max(st["months"], key=lambda x: x["leavers"])
        print(f"  离职最多的月份：{peak['ym']}，{peak['leavers']} 人（{pct(peak['rate'])}）")
        rows = [[m["ym"], m["avg"], m["leavers"], pct(m["rate"])] for m in st["months"] if m["leavers"]]
        if rows:
            print_table(["月份", "平均人数", "离职", "离职率"], rows)
        else:
            print("  各月都没有离职记录")
    print("\n七、预警")
    if st["alerts"]:
        for x in st["alerts"]:
            print(f"  {x['level']} {x['obj']}：{x['issue']}")
            print(f"     建议：{x['advice']}")
    else:
        print("  没有触发预警线")

    issues = validate(recs)
    bad = [i for i in issues if i["level"] == "✘"]
    print(f"\n数据检查：✘ {len(bad)} 条，⚠ {len([i for i in issues if i['level'] == '⚠'])} 条"
          + ("（先跑 check 看怎么改）" if bad else ""))
    print("\n已生成：")
    print(f"  {xls}")
    print("    7 张表：总览、按部门、原因分布、司龄分布、月度趋势、离职明细、预警清单")
    print("口径：离职率用（期初 + 期末）÷ 2 的平均人数做分母；部门同理，只有期末数时改用期末口径并在表里标出。")
    return 0


def cmd_check(a):
    print("离职分析自检")
    print("=" * 46)
    print("一、内置算例（手算核对）")
    ok, total = selftest()
    print(f"  {ok}/{total} 项通过")
    if a.file:
        f, name, cols, recs, head, start, end = load(a)
        issues = validate(recs)
        bad = [i for i in issues if i["level"] == "✘"]
        warn = [i for i in issues if i["level"] == "⚠"]
        info = [i for i in issues if i["level"] == "·"]
        print(f"\n二、数据检查：{f.name}（工作表「{name}」）　{len(recs)} 行")
        print("认出 " + str(len(cols)) + " 列：" + "、".join(ROLE_NAME[r] for r in ROLE_ORDER if r in cols))
        for role in ("hire", "leave"):
            if role not in cols:
                print(f"  ⚠ 缺列：{ROLE_NAME[role]}" + ("（没有离职日就不算离职率）" if role == "leave" else "（没有入职日就没法算在册）"))

        def dump(items, tag, head_txt):
            if not items:
                print(f"{tag} {head_txt}（0）")
                return
            print(f"{tag} {head_txt}（{len(items)}）")
            for i, x in enumerate(items, 1):
                print(f"  {i}. {x['who']}（第 {x['row']} 行）　{x['what']}")
                print(f"     怎么改：{x['fix']}")

        print()
        dump(bad, "✘", "必须改：不改的话在册人数、离职率和司龄都会算错")
        print()
        dump(warn, "⚠", "留意：类型、原因或工号对不上")
        print()
        dump(info, "·", "看情况：不一定是错，知道就行")
        print(f"\n合计：{len(recs)} 行，✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
        if bad:
            print("先把 ✘ 改掉，再跑 analyze；不然离职率不可信。")
        else:
            print("✘ 没有；可以跑 analyze 出离职分析表。")
    else:
        print("\n没给花名册：只跑了内置算例。要查自己的表：check 花名册.xlsx")
    return 0 if ok else 2


def selftest():
    checks = []

    def ck(name, got, want, tol=1e-6):
        if isinstance(want, bool):
            good = got == want
        elif isinstance(want, (int, float)) and isinstance(got, (int, float)):
            good = abs(got - want) <= tol
        else:
            good = got == want
        checks.append((good, name, got, want))
        print(f"  {'✔' if good else '✘'} {name}" + ("" if good else f"（算出来 {got!r}，应为 {want!r}）"))

    # 1. 整体：期初 100、期末 96、离职 12 → 平均 98、离职率 12.2%
    recs = _overall_case()
    st = analyze(recs, date(2026, 1, 1), date(2026, 12, 31))
    ck("期初在册 100 人", st["begin"], 100)
    ck("期末在册 96 人", st["end_n"], 96)
    ck("平均人数 (100+96)/2 = 98", st["avg"], 98.0)
    ck("期间入职 8 人（96 = 100 − 12 + 8）", st["hires"], 8)
    ck("期间离职 12 人", st["leavers"], 12)
    ck("主动 9 / 被动 3", (st["active"], st["passive"]), (9, 3))
    ck("年离职率 12/98 = 12.2%", round(st["rate"] * 100, 1), 12.2, 1e-9)
    ck("期初口径 12/100 = 12.0%", round(st["rate_begin"] * 100, 1), 12.0, 1e-9)
    ck("主动离职率 9/98 = 9.2%", round(st["active_rate"] * 100, 1), 9.2, 1e-9)

    # 2. 部门：销售 50 人、离职 8 → 平均 49 → 16.3%
    sales = next(d for d in st["depts"] if d["dept"] == "销售部")
    ck("销售期初 50 / 期末 48 / 平均 49", (sales["begin"], sales["end"], sales["avg"]), (50, 48, 49.0))
    ck("销售离职率 8/49 = 16.3%", round(sales["rate"] * 100, 1), 16.3, 1e-9)
    ck("销售口径为平均", sales["basis"], "平均")

    # 2b. 只有期末在册人数时，部门改用期末口径并标注
    st_end = analyze(_overall_case(), date(2026, 1, 1), date(2026, 12, 31),
                     head={"total": {"begin": None, "end": 96},
                           "dept": {"销售部": {"begin": None, "end": 48}}})
    sales_end = next(d for d in st_end["depts"] if d["dept"] == "销售部")
    ck("只有在册期末数：销售按期末口径 8/48 = 16.7%",
       (sales_end["basis"], round(sales_end["rate"] * 100, 1)), ("期末", 16.7), 1e-9)

    # 3. 在职时长：12 人合计 30 年 → 平均 2.5 年
    ck("平均在职 30/12 = 2.5 年", st["avg_tenure"], 2.5, 1e-9)

    # 4. 新人 90 天：3 ÷ 20 = 15%
    nh = analyze(_newhire_case(), date(2026, 1, 1), date(2026, 12, 31))
    ck("期间入职 20 人", nh["new_hires"], 20)
    ck("90 天内离职 3 人", nh["new_leavers"], 3)
    ck("新人流失率 3/20 = 15.0%", round(nh["new_rate"] * 100, 1), 15.0, 1e-9)

    # 5. 原因分布：薪资 5、发展 3、家庭 2、其他 2
    rr = analyze(_reason_case(), date(2026, 1, 1), date(2026, 12, 31))
    got = [(x["name"], x["n"], round(x["share"] * 100, 1)) for x in rr["reasons"]]
    ck("原因分布 薪资 5 / 发展 3 / 家庭 2 / 其他 2",
       got, [("薪资", 5, 41.7), ("发展", 3, 25.0), ("家庭", 2, 16.7), ("其他", 2, 16.7)], 1e-9)

    # 6. 日期倒挂：入职日晚于离职日 → 报异常
    bad_rec = _mk(date(2026, 5, 1), date(2026, 3, 1))
    issues = validate([bad_rec])
    ck("入职日晚于离职日 → ✘ 异常",
       any(i["level"] == "✘" and "入职日" in i["what"] and "晚于" in i["what"] for i in issues), True)

    # 7. 没填司龄时按日期算：2023-07-01 到 2025-07-01 ≈ 2.0 年
    one = analyze([_mk(date(2023, 7, 1), date(2025, 7, 1))], date(2025, 1, 1), date(2025, 12, 31))
    ck("按入职/离职日算司龄 ≈ 2.0 年", round(one["avg_tenure"], 1), 2.0, 1e-9)

    # 8. 空表：不除以零
    zero = analyze([], date(2026, 1, 1), date(2026, 12, 31))
    ck("空表离职率为空、不除以零", zero["rate"], None)

    ok = sum(1 for g, *_ in checks if g)
    return ok, len(checks)


def _mk(hire, leave=None, dept="销售部", rtype="", reason="", tenure=None):
    return {"row": 0, "no": "", "name": "", "dept": dept, "post": "", "level": "",
            "hire": hire, "leave": leave, "rtype": rtype, "reason": reason,
            "tenure": tenure, "bad": [],
            "valid": hire is not None and (leave is None or leave >= hire)}


def _overall_case():
    recs = []
    # 销售：期初 50 = 42 在册 + 8 离职；期末 48 = 42 + 6 入职
    for _ in range(42):
        recs.append(_mk(date(2021, 3, 1), dept="销售部"))
    for m in (1, 3, 5, 7, 9, 11):
        recs.append(_mk(date(2026, m, 10), dept="销售部"))
    # 生产：期初 50 = 46 在册 + 4 离职；期末 48 = 46 + 2 入职
    for _ in range(46):
        recs.append(_mk(date(2019, 6, 1), dept="生产部"))
    for m in (2, 6):
        recs.append(_mk(date(2026, m, 1), dept="生产部"))
    # 12 位离职人员：期初都在，离职日都在期间内；司龄合计 30 年，原因 5/3/2/2
    spec = [
        ("销售部", date(2026, 2, 15), "主动"), ("销售部", date(2026, 3, 20), "主动"),
        ("销售部", date(2026, 5, 10), "主动"), ("销售部", date(2026, 6, 30), "主动"),
        ("销售部", date(2026, 8, 8), "主动"), ("销售部", date(2026, 9, 15), "主动"),
        ("销售部", date(2026, 10, 20), "被动"), ("销售部", date(2026, 11, 12), "被动"),
        ("生产部", date(2026, 4, 5), "主动"), ("生产部", date(2026, 7, 7), "主动"),
        ("生产部", date(2026, 9, 1), "主动"), ("生产部", date(2026, 12, 1), "被动"),
    ]
    tenures = [0.5, 1, 1.5, 2, 2, 2.5, 2.5, 3, 3, 4, 4, 4]  # 合计 30 年
    reasons = ["薪资"] * 5 + ["发展"] * 3 + ["家庭"] * 2 + ["其他"] * 2
    for k, (dept, d, kind) in enumerate(spec):
        recs.append(_mk(date(2020, 1, 1), d, dept=dept, rtype=kind,
                        reason=reasons[k], tenure=tenures[k]))
    return recs


def _newhire_case():
    recs = []
    leaves = {0: date(2026, 2, 1), 2: date(2026, 3, 15), 5: date(2026, 4, 1)}
    for k in range(20):
        hire = date(2026, 1, 10) + timedelta(days=k)
        recs.append(_mk(hire, leaves.get(k), dept="生产部",
                        reason="个人原因" if k in leaves else ""))
    recs.append(_mk(date(2020, 5, 1), date(2026, 6, 1), dept="生产部", reason="家庭"))
    return recs


def _reason_case():
    recs = []
    for reason, n in (("薪资", 5), ("发展", 3), ("家庭", 2), ("其他", 2)):
        for _ in range(n):
            recs.append(_mk(date(2020, 1, 1), date(2026, 3, 1), dept="销售部", reason=reason))
    return recs


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    y = int(getattr(a, "year", None) or date.today().year)

    def d(yy, mm, dd):
        return date(yy, mm, dd)

    rows = []

    def add(no, name, dept, post, level, hire, leave=None, rtype="", reason=""):
        rows.append([no, name, dept, post, level, hire, leave, rtype, reason, ""])

    add("S001", "张建国", "销售部", "大客户经理", "P6", d(2019, 3, 4))
    add("S002", "李秀兰", "销售部", "销售代表", "P4", d(2021, 7, 12))
    add("S003", "王志强", "销售部", "销售主管", "P7", d(2018, 5, 20))
    add("S004", "刘敏", "销售部", "销售代表", "P4", d(2022, 9, 1))
    add("S005", "陈晓东", "销售部", "销售代表", "P5", d(2020, 11, 16))
    add("S006", "赵丽华", "销售部", "销售助理", "P3", d(2023, 2, 6))
    add("S007", "孙浩", "销售部", "销售代表", "P4", d(2021, 4, 19), d(y, 2, 10), "主动", "薪资偏低，同行给得多")
    add("S008", "周婷", "销售部", "销售代表", "P5", d(2019, 8, 26), d(y, 3, 28), "主动", "想转岗做市场，公司没有通道")
    add("S009", "吴刚", "销售部", "区域经理", "P7", d(2017, 6, 1), d(y, 6, 30), "被动", "连续两个季度未达标，协商解除")
    add("S010", "郑洁", "销售部", "销售代表", "P4", d(2022, 10, 8), d(y, 9, 19), "主动", "回老家照顾父母")
    add("S011", "冯磊", "销售部", "销售代表", "P4", d(y, 1, 5))
    add("S012", "蒋雯", "销售部", "销售助理", "P3", d(y, 4, 12))
    add("P001", "韩雪", "生产部", "车间主任", "P6", d(2016, 3, 14))
    add("P002", "杨帆", "生产部", "班组长", "P5", d(2018, 9, 3))
    add("P003", "朱琳", "生产部", "操作工", "P3", d(2021, 5, 11))
    add("P004", "秦勇", "生产部", "操作工", "P3", d(2020, 2, 17))
    add("P005", "许静", "生产部", "质检员", "P4", d(2022, 6, 6))
    add("P006", "何军", "生产部", "设备维修", "P4", d(2019, 11, 25))
    add("P007", "吕娜", "生产部", "操作工", "P3", d(2023, 3, 13), d(y, 4, 18), "主动", "薪资涨幅跟不上物价")
    add("P008", "施磊", "生产部", "操作工", "P3", d(2021, 8, 30), d(y, 8, 7), "主动", "和班组长合不来")
    add("P009", "孔祥", "生产部", "操作工", "P3", d(2024, 1, 8), d(y, 5, 20), "被动", "试用期考核不合格")
    add("P010", "曹颖", "生产部", "统计员", "P4", d(y, 2, 3))
    add("R001", "沈立", "研发部", "硬件工程师", "P6", d(2018, 4, 9))
    add("R002", "韦晴", "研发部", "软件工程师", "P6", d(2020, 7, 20))
    add("R003", "马超", "研发部", "测试工程师", "P5", d(2021, 10, 12))
    add("R004", "章宁", "研发部", "结构工程师", "P5", d(2019, 12, 2))
    add("R005", "苏航", "研发部", "研发经理", "P8", d(2016, 8, 15))
    add("R006", "潘越", "研发部", "软件工程师", "P5", d(2022, 3, 7), d(y, 7, 11), "主动", "晋升无望，去了创业公司")
    add("R007", "范琳", "研发部", "助理工程师", "P3", d(y, 3, 2))
    add("A001", "董倩", "行政部", "行政主管", "P5", d(2017, 11, 6))
    add("A002", "袁媛", "行政部", "前台", "P3", d(2021, 6, 21))
    add("A003", "钟诚", "行政部", "司机", "P3", d(2020, 9, 14))
    add("A004", "谭雪", "行政部", "保洁", "P2", d(2022, 12, 5))
    add("A005", "贺伟", "行政部", "行政专员", "P3", d(y, 5, 8))
    add("A006", "龚敏", "行政部", "行政专员", "P3", d(2023, 7, 17), d(y, 10, 9), "主动", "家搬到外地，通勤太远")
    # 故意留的问题
    add("R008", "林立", "研发部", "算法工程师", "P6", d(y, 5, 1), d(y, 3, 1), "被动", "入职日晚于离职日（示例问题）")
    add("P007", "吕娜", "生产部", "操作工", "P3", d(2023, 3, 13))  # 工号重复（示例问题）
    add("A007", "谭勇", "行政部", "保安", "P2", d(2019, 4, 22), d(y, 6, 15), "主动", "")  # 离职没原因

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "花名册.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "花名册.xlsx"
    out = hk.new_path(out)

    wb = Workbook()
    ws = wb.active
    ws.title = "花名册"
    ws["A1"] = f"示例花名册（{y} 年，姓名和日期都是编的，只用来试 check / analyze）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["工号", "姓名", "部门", "岗位", "职级", "入职日", "离职日", "离职类型", "离职原因", "司龄"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(rows, 3):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j in (6, 7):
                c.number_format = "yyyy-mm-dd"
    for j, w in enumerate([9, 10, 10, 16, 7, 11, 11, 9, 28, 7], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C3"
    wb.save(str(out))

    print(f"已存：{out}")
    print(f"共 {len(rows)} 行，{len({r[0] for r in rows})} 个不同工号；故意留了 3 处问题，用来试 check：")
    print("  1. 林立（R008）：入职日晚于离职日")
    print("  2. 吕娜（P007）出现两次：工号重复")
    print("  3. 谭勇（A007）：离职了但没填离职原因")
    print(f"\n接着跑：check {out.name}　和　analyze {out.name} --year {y}")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读花名册、能写离职分析 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    print("这个技能不需要 Word、不画日历；只用标准库加 openpyxl。")
    print("在本机运行：不联网、不用 Key、不上传花名册，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="ta.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("analyze", help="出离职分析 Excel")
    c.add_argument("file")
    c.add_argument("--sheet", help="Excel 里第几张表")
    c.add_argument("--year", type=int, help="分析哪一年（默认今年）")
    c.add_argument("--start", help="期间开始日，如 2026-01-01")
    c.add_argument("--end", help="期间结束日，如 2026-12-31")
    c.add_argument("--headcount", help="可选的各部门期初/期末在册人数表")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="内置算例自检 + 花名册数据检查")
    c.add_argument("file", nargs="?")
    c.add_argument("--sheet")
    c.add_argument("--year", type=int)
    c.add_argument("--start")
    c.add_argument("--end")
    c.add_argument("--headcount")

    c = s.add_parser("sample", help="造一份示例花名册")
    c.add_argument("--out", help="存到哪（默认当前目录 花名册.xlsx）")
    c.add_argument("--year", type=int, help="示例数据用哪一年（默认今年）")

    return hk.run(p, {"analyze": cmd_analyze, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
