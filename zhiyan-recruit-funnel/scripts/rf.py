"""招聘漏斗分析：读候选人表（姓名、岗位、部门、渠道、投递/初筛/面试/复试/offer/入职各环节日期和结果），
可选渠道费用表（渠道、期间、费用）和岗位需求表（岗位、需求人数、开放日期、期望到岗日），算 投递→初筛通过→
面试→复试通过→offer→入职 各环节人数、环节转化率和累计转化率、各环节周期（平均和中位数）、按渠道的转化和
单人入职成本、按岗位的达成率和超期、卡在某环节太久的待跟进名单；出《招聘漏斗.xlsx》（带柱状图）和
《招聘周报.docx》。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import statistics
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

DISCLAIM = "漏斗只按表里填的日期和结果算：结果没填的按「还没走到这一步」处理；渠道成本只算费用表里填的钱，不含内部人力。"

STAGES = ["投递", "初筛通过", "面试", "复试通过", "offer", "入职"]

ALIASES = {
    "name": ("姓名", "候选人", "候选人姓名", "应聘者", "名字"),
    "job": ("岗位", "应聘岗位", "职位", "招聘岗位", "应聘职位", "岗位名称"),
    "dept": ("部门", "用人部门", "所属部门"),
    "channel": ("渠道", "来源", "招聘渠道", "简历来源", "来源渠道"),
    "apply_d": ("投递日期", "投递时间", "投递日", "简历日期", "应聘日期", "申请日期"),
    "screen_r": ("初筛结果", "简历筛选结果", "筛选结果", "初筛"),
    "screen_d": ("初筛日期", "筛选日期", "简历筛选日期"),
    "iv_d": ("面试日期", "初试日期", "一面日期", "面试时间"),
    "iv_r": ("面试结果", "初试结果", "一面结果"),
    "iv2_d": ("复试日期", "二面日期", "终面日期", "复试时间"),
    "iv2_r": ("复试结果", "二面结果", "终面结果"),
    "offer_d": ("offer日期", "发offer日期", "录用日期", "offer发放日期", "录用通知日期"),
    "offer_r": ("offer结果", "录用结果", "是否接受offer", "offer状态"),
    "join_d": ("入职日期", "到岗日期", "报到日期", "入职时间"),
    "phone": ("手机", "电话", "手机号", "联系方式"),
}
ROLE_NAME = {"name": "姓名", "job": "岗位", "dept": "部门", "channel": "渠道", "apply_d": "投递日期",
             "screen_r": "初筛结果", "screen_d": "初筛日期", "iv_d": "面试日期", "iv_r": "面试结果",
             "iv2_d": "复试日期", "iv2_r": "复试结果", "offer_d": "offer日期", "offer_r": "offer结果",
             "join_d": "入职日期", "phone": "手机"}
COST_AL = {"channel": ALIASES["channel"], "period": ("期间", "月份", "时间", "日期", "月"),
           "cost": ("费用", "金额", "成本", "渠道费用", "花费", "支出")}
NEED_AL = {"job": ALIASES["job"], "dept": ALIASES["dept"], "need": ("需求人数", "需求", "编制", "招聘人数", "人数", "计划人数"),
           "open_d": ("开放日期", "发布日期", "开始日期", "需求日期", "启动日期"),
           "due_d": ("期望到岗日", "期望到岗日期", "到岗日期", "截止日期", "期望到岗", "要求到岗日")}

PASS = {"通过", "合格", "pass", "是", "y", "yes", "ok", "√", "✓", "录用", "推荐", "进入下一轮", "同意", "已通过"}
FAIL = {"不通过", "未通过", "淘汰", "不合格", "fail", "否", "n", "no", "×", "✗", "不录用", "放弃", "拒绝", "爽约", "未到", "不推荐"}
PEND = {"待定", "待反馈", "进行中", "待面试", "待安排", "待", "pending", "hold", "考虑中", "备选"}
ACCEPT = {"接受", "已接受", "同意", "接收", "accept", "accepted", "是", "y", "yes", "已入职", "入职"}
REJECT = {"拒绝", "已拒绝", "不接受", "reject", "rejected", "否", "n", "no", "放弃", "毁约", "撤回"}

DATE_RE = re.compile(r"(?P<y>\d{4})\s*[-/.年]\s*(?P<m>\d{1,2})\s*[-/.月]\s*(?P<d>\d{1,2})\s*日?"
                     r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)")
EXCEL_EPOCH = date(1899, 12, 30)


# ---------- 通用 ----------

def norm(h):
    s = unicodedata.normalize("NFKC", str(h or "")).strip().lower()
    s = re.sub(r"\s+", "", s)
    s = re.sub(r"[(][^)]*[)]", "", s)
    return s.replace(":", "")


def clean(v):
    return re.sub(r"\s+", " ", str(v if v is not None else "")).strip()


def is_blank(v):
    return v is None or str(v).strip() == ""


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
    m = DATE_RE.search(str(v))
    if not m:
        return None
    try:
        if m.group("y"):
            return date(int(m.group("y")), int(m.group("m")), int(m.group("d")))
        return date(int(m.group("y8")), int(m.group("m8")), int(m.group("d8")))
    except ValueError:
        return None


def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = unicodedata.normalize("NFKC", str(v)).strip().replace(",", "").replace("¥", "").replace("元", "").replace("人", "")
    try:
        return float(s)
    except ValueError:
        return None


def find_cols(headers, aliases):
    hs = [norm(h) for h in headers]
    found, used = {}, set()
    for role, al in aliases.items():
        for i, h in enumerate(hs):
            if i not in used and h and h in al:
                found[role] = i
                used.add(i)
                break
    cand = []
    for role, al in aliases.items():
        if role in found:
            continue
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            hit = [a for a in al if a in h]
            if hit:
                cand.append((-max(map(len, hit)), i, role))
    for _, i, role in sorted(cand):
        if role not in found and i not in used:
            found[role] = i
            used.add(i)
    return found


def open_sheets(f):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        text = hk.read_text(f)
        delim = "\t" if text[:4000].count("\t") > text[:4000].count(",") else ","
        return [(f.stem, [list(r) for r in csv.reader(io.StringIO(text), delimiter=delim)])]
    if suffix == ".xls":
        raise hk.UserError("老的 .xls 打不开：用 Excel 或 WPS 打开，另存为 .xlsx 再跑")
    try:
        from openpyxl import load_workbook
        wb = load_workbook(str(f), data_only=True, read_only=True)
    except ImportError:
        raise hk.UserError("没装 openpyxl：pip install -r requirements.txt")
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"{f.name} 打不开（{type(e).__name__}）：确认没加密、不是 .xls 改了后缀")
    try:
        out = []
        for name in wb.sheetnames:
            rows = [list(r) for r in wb[name].iter_rows(values_only=True)]
            rows = [r for r in rows if any(not is_blank(v) for v in r)]
            if rows:
                out.append((name, rows[:50000]))
        return out
    finally:
        wb.close()


def classify(rows):
    best = (0, None, None, None)
    for i, r in enumerate(rows[:10]):
        c = find_cols(r, ALIASES)
        if "name" in c and "apply_d" in c and len(c) > best[0]:
            best = (len(c), "cand", i, c)
    if best[1]:
        return best[1:]
    for i, r in enumerate(rows[:10]):
        c = find_cols(r, NEED_AL)
        if "job" in c and "need" in c:
            return "need", i, c
        c = find_cols(r, COST_AL)
        if "channel" in c and "cost" in c and "name" not in find_cols(r, ALIASES):
            return "cost", i, c
    return None, None, None


def result_kind(v, accept=False):
    """返回 pass / fail / pend / None（空）/ '?'（认不出）"""
    if is_blank(v):
        return None
    s = norm(v)
    if accept:
        if s in ACCEPT:
            return "pass"
        if s in REJECT:
            return "fail"
    if s in PASS:
        return "pass"
    if s in FAIL:
        return "fail"
    if s in PEND:
        return "pend"
    for k in ("不通过", "未通过", "淘汰", "拒绝", "放弃", "不合格"):
        if k in s:
            return "fail"
    for k in ("通过", "接受", "合格"):
        if k in s:
            return "pass"
    if "待" in s:
        return "pend"
    return "?"


# ---------- 读数据 ----------

def load(a):
    files = [hk.need_file(p, ".xlsx", ".xlsm", ".csv", ".xls") for p in a.files]
    if a.cost:
        files.append(hk.need_file(a.cost, ".xlsx", ".xlsm", ".csv", ".xls"))
    if a.need:
        files.append(hk.need_file(a.need, ".xlsx", ".xlsm", ".csv", ".xls"))
    got = {"cand": [], "cost": [], "need": []}
    for f in files:
        for name, rows in open_sheets(f):
            kind, hi, c = classify(rows)
            if kind:
                got[kind].append((f"{f.name}「{name}」", rows, hi, c))
    if not got["cand"]:
        raise hk.UserError("没认出候选人表：表头至少要有「姓名」和「投递日期」，再加岗位、渠道、各环节日期和结果")
    prob = []

    def add(lv, where, what, fix):
        prob.append((lv, where, what, fix))

    cands, cols_seen = [], set()
    for src, rows, hi, c in got["cand"]:
        cols_seen |= set(c)
        for rn, r in enumerate(rows[hi + 1:], hi + 2):
            def g(k):
                return r[c[k]] if k in c and c[k] < len(r) else None
            name = clean(g("name"))
            if not name:
                continue
            x = {"rn": rn, "src": src, "name": name, "job": clean(g("job")), "dept": clean(g("dept")),
                 "channel": clean(g("channel")), "phone": clean(g("phone"))}
            where = f"{src} 第 {rn} 行（{name}）"
            for k in ("apply_d", "screen_d", "iv_d", "iv2_d", "offer_d", "join_d"):
                raw = g(k)
                x[k] = parse_date(raw)
                if not is_blank(raw) and x[k] is None:
                    add("✘", where, f"{ROLE_NAME[k]}「{clean(raw)}」认不出", "写成 2026-11-03 这样带年份的日期")
            for k in ("screen_r", "iv_r", "iv2_r", "offer_r"):
                raw = g(k)
                x[k] = result_kind(raw, accept=(k == "offer_r"))
                x[k + "_raw"] = clean(raw)
                if x[k] == "?":
                    ok = "接受 / 拒绝" if k == "offer_r" else "通过 / 不通过 / 待定"
                    add("✘", where, f"{ROLE_NAME[k]}写的是「{clean(raw)}」，认不出", f"只写 {ok}")
            cands.append(x)
    if not cands:
        raise hk.UserError("候选人表表头认出来了，但一行也没读到")

    costs = []
    for src, rows, hi, c in got["cost"]:
        for rn, r in enumerate(rows[hi + 1:], hi + 2):
            def g(k):
                return r[c[k]] if k in c and c[k] < len(r) else None
            ch = clean(g("channel"))
            v = to_num(g("cost"))
            if not ch:
                continue
            if v is None:
                add("⚠", f"{src} 第 {rn} 行", f"渠道「{ch}」的费用「{clean(g('cost'))}」不是数字，没算", "写成数字")
                continue
            costs.append({"channel": ch, "period": clean(g("period")), "cost": v})

    needs = {}
    for src, rows, hi, c in got["need"]:
        for rn, r in enumerate(rows[hi + 1:], hi + 2):
            def g(k):
                return r[c[k]] if k in c and c[k] < len(r) else None
            job = clean(g("job"))
            if not job:
                continue
            n = to_num(g("need"))
            if n is None or n <= 0:
                add("⚠", f"{src} 第 {rn} 行", f"岗位「{job}」需求人数「{clean(g('need'))}」不是正数", "写成数字")
                n = 0
            needs[job] = {"job": job, "dept": clean(g("dept")), "need": int(n), "open_d": parse_date(g("open_d")),
                          "due_d": parse_date(g("due_d")), "rn": rn}
    return {"cands": cands, "costs": costs, "needs": needs, "prob": prob, "cols": cols_seen,
            "srcs": {k: [s for s, *_ in v] for k, v in got.items()}}


# ---------- 计算 ----------

def stage_flags(x):
    """每个环节是否到达：投递、初筛通过、面试、复试通过、offer、入职"""
    s = [True]
    s.append(x["screen_r"] == "pass" or (x["screen_r"] is None and bool(x["iv_d"] or x["iv_r"] or x["iv2_d"] or x["offer_d"] or x["join_d"])))
    s.append(bool(x["iv_d"]) or x["iv_r"] in ("pass", "fail") or bool(x["iv2_d"] or x["iv2_r"] or x["offer_d"] or x["join_d"]))
    s.append(x["iv2_r"] == "pass" or (x["iv2_r"] is None and bool(x["offer_d"] or x["offer_r"] or x["join_d"])))
    s.append(bool(x["offer_d"]) or x["offer_r"] in ("pass", "fail") or bool(x["join_d"]))
    s.append(bool(x["join_d"]))
    # 后面的环节到了，前面一定算到了
    for i in range(len(s) - 2, -1, -1):
        s[i] = s[i] or s[i + 1]
    return s


def validate(d, a):
    prob = d["prob"]

    def add(lv, where, what, fix):
        prob.append((lv, where, what, fix))

    order = [("apply_d", "投递"), ("screen_d", "初筛"), ("iv_d", "面试"), ("iv2_d", "复试"), ("offer_d", "offer"), ("join_d", "入职")]
    seen = {}
    for x in d["cands"]:
        where = f"{x['src']} 第 {x['rn']} 行（{x['name']}）"
        if x["apply_d"] is None:
            add("✘", where, "投递日期空着", "补上投递日期；周期和超期都从投递算")
        last = None
        for k, lab in order:
            v = x[k]
            if v is None:
                continue
            if last and v < last[0]:
                add("✘", where, f"{lab}日期 {v} 早于{last[1]}日期 {last[0]}，日期顺序倒了", "核对两个日期，常见是年份或月日写反")
            last = (v, lab)
        if x["join_d"] and not (x["offer_d"] or x["offer_r"] == "pass"):
            add("✘", where, f"填了入职日期 {x['join_d']}，但没有 offer 日期也没写接受 offer", "补上 offer 日期和 offer 结果（接受）")
        if x["join_d"] and x["offer_r"] == "fail":
            add("✘", where, "offer 结果写的拒绝，却有入职日期", "核对 offer 结果或入职日期")
        if not x["channel"]:
            add("⚠", where, "渠道空着，按渠道统计时算「（未填）」", "补上渠道，比如 Boss直聘、内推、猎头")
        if not x["job"]:
            add("⚠", where, "岗位空着", "补上应聘岗位")
        key = (re.sub(r"\s+", "", x["name"]), x["job"])
        if key in seen:
            add("⚠", where, f"和第 {seen[key]['rn']} 行同一人投同一岗位，算重复投递", "确认是不是同一个人；是的话合并成一行（保留进度更靠后的）")
            x["dup"] = True
        else:
            seen[key] = x
            x["dup"] = False
        if d["needs"] and x["job"] and x["job"] not in d["needs"]:
            x["job_miss"] = True
    miss_jobs = {}
    for x in d["cands"]:
        if x.get("job_miss"):
            miss_jobs.setdefault(x["job"], []).append(x["rn"])
    for j, rns in miss_jobs.items():
        add("⚠", "岗位需求表", f"岗位「{j}」不在岗位需求表里（{len(rns)} 人，第 {rns[0]} 行起），达成率没算它",
            "岗位需求表补上这个岗位，或者把候选人表里的岗位名改成需求表里的写法")
    if "channel" not in d["cols"]:
        add("⚠", "候选人表", "没有渠道列，按渠道统计全算「（未填）」", "加一列「渠道」")


def pct(a, b):
    return None if not b else a / b


def fp(x, nd=1):
    return "—" if x is None else f"{x * 100:.{nd}f}%"


def days(a, b):
    return (b - a).days if a and b and b >= a else None


def stat(vals):
    vals = [v for v in vals if v is not None]
    if not vals:
        return {"n": 0, "avg": None, "med": None, "min": None, "max": None}
    return {"n": len(vals), "avg": sum(vals) / len(vals), "med": statistics.median(vals), "min": min(vals), "max": max(vals)}


def funnel_counts(cs):
    n = [0] * len(STAGES)
    for x in cs:
        for i, f in enumerate(x["flags"]):
            n[i] += f
    return n


def compute(d, a, today):
    cs = [x for x in d["cands"] if not x["dup"]]
    for x in d["cands"]:
        x["flags"] = stage_flags(x)
    n = funnel_counts(cs)
    funnel = []
    for i, s in enumerate(STAGES):
        funnel.append({"stage": s, "n": n[i], "step": pct(n[i], n[i - 1]) if i else 1.0, "cum": pct(n[i], n[0])})

    cyc_def = [("投递→初筛", "apply_d", "screen_d"), ("初筛→面试", "screen_d", "iv_d"), ("面试→复试", "iv_d", "iv2_d"),
               ("复试→offer", "iv2_d", "offer_d"), ("offer→入职", "offer_d", "join_d"), ("投递→offer", "apply_d", "offer_d"),
               ("投递→入职", "apply_d", "join_d")]
    cycles = [{"name": nm, **stat([days(x[k1], x[k2]) for x in cs])} for nm, k1, k2 in cyc_def]

    # 渠道
    cost_by = {}
    for c in d["costs"]:
        cost_by[c["channel"]] = cost_by.get(c["channel"], 0) + c["cost"]
    chans = {}
    for x in cs:
        chans.setdefault(x["channel"] or "（未填）", []).append(x)
    for ch in cost_by:
        chans.setdefault(ch, [])
    ch_rows = []
    for ch, xs in chans.items():
        cn = funnel_counts(xs) if xs else [0] * 6
        cost = cost_by.get(ch)
        ch_rows.append({"channel": ch, "n": cn, "conv_screen": pct(cn[1], cn[0]), "conv_offer": pct(cn[4], cn[0]),
                        "conv_join": pct(cn[5], cn[0]), "cost": cost, "per_join": (cost / cn[5]) if cost is not None and cn[5] else None,
                        "per_apply": (cost / cn[0]) if cost is not None and cn[0] else None,
                        "cyc": stat([days(x["apply_d"], x["join_d"]) for x in xs])["avg"]})
    ch_rows.sort(key=lambda r: (-r["n"][5], -r["n"][0], r["channel"]))

    # 岗位
    jobs = {}
    for x in cs:
        jobs.setdefault(x["job"] or "（未填）", []).append(x)
    job_rows = []
    keys = list(d["needs"]) + [j for j in jobs if j not in d["needs"]]
    for j in keys:
        xs = jobs.get(j, [])
        nd = d["needs"].get(j)
        cn = funnel_counts(xs) if xs else [0] * 6
        need = nd["need"] if nd else None
        joined = cn[5]
        open_days = (today - nd["open_d"]).days if nd and nd["open_d"] else None
        overdue = bool(nd and nd["due_d"] and today > nd["due_d"] and need and joined < need)
        job_rows.append({"job": j, "dept": (nd or {}).get("dept") or (xs[0]["dept"] if xs else ""), "need": need, "n": cn,
                         "joined": joined, "rate": pct(joined, need) if need else None, "gap": max(0, need - joined) if need else None,
                         "open_d": nd["open_d"] if nd else None, "due_d": nd["due_d"] if nd else None,
                         "open_days": open_days, "overdue": overdue,
                         "over_days": (today - nd["due_d"]).days if overdue else None, "in_need": bool(nd)})

    # 待跟进
    stale = []
    for x in cs:
        st = stuck(x, today)
        if st and st[2] > a.stale:
            stale.append({"x": x, "at": st[0], "since": st[1], "days": st[2], "todo": st[3]})
    stale.sort(key=lambda s: -s["days"])
    return {"funnel": funnel, "cycles": cycles, "channels": ch_rows, "jobs": job_rows, "stale": stale,
            "n_dup": sum(1 for x in d["cands"] if x["dup"]), "n": len(cs)}


def stuck(x, today):
    """候选人当前卡在哪：返回（环节, 从哪天起, 停留天数, 下一步）；已结束（入职、被淘汰、拒 offer）返回 None"""
    if x["join_d"]:
        return None
    if "fail" in (x["screen_r"], x["iv_r"], x["iv2_r"], x["offer_r"]):
        return None
    if x["offer_d"] or x["offer_r"] == "pass":
        base = x["offer_d"]
        what = ("已接受 offer 待入职", "确认到岗日期") if x["offer_r"] == "pass" else ("offer 已发待答复", "催候选人答复 offer")
    elif x["iv2_d"] or x["iv2_r"] == "pass":
        base = x["iv2_d"]
        what = ("复试通过待发 offer", "走 offer 审批") if x["iv2_r"] == "pass" else ("复试后待反馈", "催面试官给复试结果")
    elif x["iv_d"] or x["iv_r"] == "pass":
        base = x["iv_d"]
        what = ("面试通过待安排复试", "约复试") if x["iv_r"] == "pass" else ("面试后待反馈", "催面试官给面试结果")
    elif x["screen_r"] == "pass":
        base = x["screen_d"] or x["apply_d"]
        what = ("初筛通过待约面试", "约面试")
    else:
        base = x["screen_d"] or x["apply_d"]
        what = ("投递后待初筛", "看简历给初筛结果")
    if base is None or base > today:
        return None
    return what[0], base, (today - base).days, what[1]


# ---------- Excel ----------

def write_xlsx(out, d, c, a, today):
    from openpyxl import Workbook
    from openpyxl.chart import BarChart, Reference
    from openpyxl.chart.label import DataLabelList
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    wb = Workbook()

    def sheet(ws, title, notes, head, rows, widths=None, pct_cols=()):
        ws["A1"] = title
        ws["A1"].font = Font(bold=True, size=13)
        for i, t in enumerate(notes, 2):
            ws.cell(i, 1, t)
        hr = 2 + len(notes) + 1
        for j, h in enumerate(head, 1):
            x = ws.cell(hr, j, h)
            x.font, x.fill = Font(bold=True), head_fill
            x.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for i, r in enumerate(rows, hr + 1):
            for j, v in enumerate(r, 1):
                if v is None:
                    v = "—"
                x = ws.cell(i, j, round(v, 4) if isinstance(v, float) else v)
                if j in pct_cols and isinstance(v, float):
                    x.number_format = "0.0%"
                elif isinstance(v, float):
                    x.number_format = "#,##0.0"
                elif isinstance(v, date):
                    x.number_format = "yyyy-mm-dd"
        for j, h in enumerate(head, 1):
            w = (widths or {}).get(j) or max(9, min(30, len(str(h)) * 2 + 2))
            ws.column_dimensions[get_column_letter(j)].width = w
        ws.freeze_panes = ws.cell(hr + 1, 2)
        return hr

    ws = wb.active
    ws.title = "总漏斗"
    rows = [[f["stage"], f["n"], f["step"], f["cum"], (c["funnel"][i - 1]["n"] - f["n"]) if i else None]
            for i, f in enumerate(c["funnel"])]
    hr = sheet(ws, "招聘总漏斗", [f"统计日 {today}；候选人 {c['n']} 人（重复投递 {c['n_dup']} 条已去掉）",
                                "环节转化 = 本环节人数 ÷ 上一环节人数；累计转化 = 本环节人数 ÷ 投递人数",
                                "面试、offer 按「有日期或有结果」算到达；初筛通过、复试通过按结果是「通过」算（后面环节有记录的也算通过）", DISCLAIM],
               ["环节", "人数", "环节转化", "累计转化", "流失人数"], rows, {1: 14}, pct_cols=(3, 4))
    ch = BarChart()
    ch.type = "bar"
    ch.title = "招聘漏斗"
    ch.y_axis.title = "人数"
    ch.x_axis.scaling.orientation = "maxMin"
    ch.legend = None
    data = Reference(ws, min_col=2, min_row=hr, max_row=hr + len(rows))
    cats = Reference(ws, min_col=1, min_row=hr + 1, max_row=hr + len(rows))
    ch.add_data(data, titles_from_data=True)
    ch.set_categories(cats)
    ch.dataLabels = DataLabelList()
    ch.dataLabels.showVal = True
    ch.height, ch.width = 8, 14
    ws.add_chart(ch, f"G{hr}")

    ws = wb.create_sheet("按渠道")
    rows = [[r["channel"]] + r["n"] + [r["conv_screen"], r["conv_offer"], r["conv_join"], r["cost"], r["per_apply"], r["per_join"], r["cyc"]]
            for r in c["channels"]]
    hr = sheet(ws, "按渠道", ["单人入职成本 = 渠道费用合计 ÷ 该渠道入职人数；没人入职的写 —；费用来自渠道费用表（各期间相加）"],
               ["渠道"] + STAGES + ["初筛通过率", "offer 率", "入职率", "费用合计", "单份简历成本", "单人入职成本", "平均到岗天数"],
               rows, {1: 16}, pct_cols=(8, 9, 10))
    if rows:
        bc = BarChart()
        bc.title = "各渠道投递与入职"
        bc.add_data(Reference(ws, min_col=2, min_row=hr, max_row=hr + len(rows)), titles_from_data=True)
        bc.add_data(Reference(ws, min_col=7, min_row=hr, max_row=hr + len(rows)), titles_from_data=True)
        bc.set_categories(Reference(ws, min_col=1, min_row=hr + 1, max_row=hr + len(rows)))
        bc.height, bc.width = 8, 16
        ws.add_chart(bc, f"B{hr + len(rows) + 3}")

    ws = wb.create_sheet("按岗位")
    rows = [[r["job"], r["dept"], r["need"], r["n"][0], r["n"][2], r["n"][4], r["joined"], r["rate"], r["gap"],
             r["open_d"], r["due_d"], r["open_days"], ("超期 %d 天" % r["over_days"]) if r["overdue"] else ("" if r["in_need"] else "不在需求表")]
            for r in c["jobs"]]
    hr = sheet(ws, "按岗位", ["达成率 = 已入职 ÷ 需求人数；开放天数 = 统计日 − 开放日期；过了期望到岗日还没招满的标「超期」"],
               ["岗位", "部门", "需求人数", "投递", "面试", "offer", "已入职", "达成率", "缺口", "开放日期", "期望到岗日", "开放天数", "提醒"],
               rows, {1: 16, 13: 16}, pct_cols=(8,))
    for i, r in enumerate(c["jobs"], hr + 1):
        if r["overdue"]:
            for j in range(1, 14):
                ws.cell(i, j).fill = red

    ws = wb.create_sheet("周期统计")
    rows = [[x["name"], x["n"], x["avg"], x["med"], x["min"], x["max"]] for x in c["cycles"]]
    sheet(ws, "周期统计（天）", ["间隔 = 后一环节日期 − 前一环节日期；两个日期都有、且顺序正常的才算"],
          ["区间", "样本数", "平均天数", "中位数", "最短", "最长"], rows, {1: 16})

    ws = wb.create_sheet("待跟进名单")
    rows = [[s["x"]["name"], s["x"]["job"], s["x"]["channel"], s["at"], s["since"], s["days"], s["todo"], s["x"]["phone"]] for s in c["stale"]]
    hr = sheet(ws, "待跟进名单", [f"卡在某环节超过 {a.stale} 天没推进的候选人（已入职、被淘汰、拒 offer 的不算），按停留天数从长到短"],
               ["姓名", "岗位", "渠道", "卡在", "从哪天起", "停留天数", "下一步", "手机"], rows, {4: 22, 7: 20})
    for i, s in enumerate(c["stale"], hr + 1):
        if s["days"] > a.stale * 2:
            for j in range(1, 9):
                ws.cell(i, j).fill = yellow
    if d["prob"]:
        ws = wb.create_sheet("数据问题")
        sheet(ws, "数据问题", ["✘ 必须改；⚠ 留意"], ["级别", "位置", "问题", "怎么改"], [list(p) for p in d["prob"]],
              {2: 34, 3: 60, 4: 50})
    wb.save(str(out))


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

    def h(self, text, size=13):
        q = self.p(text, size, "黑体", True, before=10, after=4)
        q.paragraph_format.keep_with_next = True
        return q

    def table(self, head, rows, widths, size=9.5):
        from docx.shared import Cm
        allr = [head] + rows
        t = self.d.add_table(rows=len(allr), cols=len(widths))
        t.style = "Table Grid"
        t.autofit = False
        for i, r in enumerate(allr):
            for j, v in enumerate(r):
                cell = t.cell(i, j)
                cell.width = Cm(widths[j])
                cell.paragraphs[0].text = ""
                self.run(cell.paragraphs[0], "—" if v is None else v, size, "黑体" if i == 0 else "宋体", i == 0)
        self.p(after=4)
        return t


def money(x):
    return "—" if x is None else f"{x:,.0f}"


def d1(x):
    return "—" if x is None else f"{x:.1f}"


def write_docx(out, d, c, a, today):
    doc = Doc()
    f = c["funnel"]
    doc.p("招聘周报", 20, "黑体", True, center=True, after=2)
    doc.p(f"统计日 {today}　候选人 {c['n']} 人", 9.5, center=True, color=(110, 110, 110), after=10)
    doc.h("一、本期概况")
    cyc = {x["name"]: x for x in c["cycles"]}
    doc.p(f"投递 {f[0]['n']} 人，初筛通过 {f[1]['n']} 人，面试 {f[2]['n']} 人，复试通过 {f[3]['n']} 人，"
          f"发 offer {f[4]['n']} 人，入职 {f[5]['n']} 人；累计入职率 {fp(f[5]['cum'])}。", 11)
    j = cyc["投递→入职"]
    doc.p(f"投递到入职平均 {d1(j['avg'])} 天（中位数 {d1(j['med'])} 天，样本 {j['n']} 人）。", 11)
    weak = min(f[1:], key=lambda x: x["step"] if x["step"] is not None else 9)
    if weak["step"] is not None:
        doc.p(f"转化最低的环节是「{weak['stage']}」，环节转化 {fp(weak['step'])}。", 11)
    doc.h("二、招聘漏斗")
    doc.table(["环节", "人数", "环节转化", "累计转化"], [[x["stage"], x["n"], fp(x["step"]), fp(x["cum"])] for x in f], [4, 3, 3, 3])
    doc.h("三、渠道效果")
    doc.table(["渠道", "投递", "入职", "入职率", "费用", "单人入职成本"],
              [[r["channel"], r["n"][0], r["n"][5], fp(r["conv_join"]), money(r["cost"]), money(r["per_join"])] for r in c["channels"]],
              [3.6, 2, 2, 2.4, 2.8, 3])
    best = [r for r in c["channels"] if r["per_join"] is not None]
    if best:
        b = min(best, key=lambda r: r["per_join"])
        doc.p(f"单人入职成本最低的是「{b['channel']}」，{money(b['per_join'])} 元/人。", 10.5)
    doc.h("四、岗位进度")
    doc.table(["岗位", "需求", "已入职", "达成率", "开放天数", "提醒"],
              [[r["job"], r["need"], r["joined"], fp(r["rate"]), r["open_days"], f"超期 {r['over_days']} 天" if r["overdue"] else ""]
               for r in c["jobs"]], [4, 1.8, 2, 2.2, 2.2, 3.6])
    doc.h("五、周期")
    doc.table(["区间", "样本", "平均天数", "中位数"], [[x["name"], x["n"], d1(x["avg"]), d1(x["med"])] for x in c["cycles"]], [4, 2.4, 3, 3])
    doc.h(f"六、待跟进（停留超过 {a.stale} 天）")
    if c["stale"]:
        doc.table(["姓名", "岗位", "卡在", "停留天数", "下一步"],
                  [[s["x"]["name"], s["x"]["job"], s["at"], s["days"], s["todo"]] for s in c["stale"][:30]], [2.4, 3.2, 4.4, 2, 4])
    else:
        doc.p("没有卡住的候选人。", 10.5)
    bad = [p for p in d["prob"] if p[0] == "✘"]
    if bad:
        doc.h("七、数据问题")
        for p in bad[:20]:
            doc.p(f"· {p[1]}：{p[2]}", 10)
    doc.p(DISCLAIM, 9, color=(120, 120, 120))
    doc.d.save(str(out))


# ---------- 命令 ----------

def get_today(a):
    if not a.today:
        return date.today()
    t = parse_date(a.today)
    if not t:
        raise hk.UserError("--today 写成 2026-12-05 这样的日期")
    return t


def cmd_funnel(a):
    if a.stale < 0:
        raise hk.UserError("--stale 不能是负数，默认 7 天")
    today = get_today(a)
    d = load(a)
    validate(d, a)
    c = compute(d, a, today)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xo = hk.new_path(out_dir / "招聘漏斗.xlsx")
    write_xlsx(xo, d, c, a, today)
    do = hk.new_path(out_dir / "招聘周报.docx")
    write_docx(do, d, c, a, today)
    print("读表：候选人 " + "、".join(d["srcs"]["cand"]) + "；渠道费用 " + ("、".join(d["srcs"]["cost"]) or "（没有）")
          + "；岗位需求 " + ("、".join(d["srcs"]["need"]) or "（没有）"))
    print("认出列：" + "、".join(ROLE_NAME[k] for k in ALIASES if k in d["cols"]))
    print(f"统计日 {today}；候选人 {c['n']} 人（重复投递 {c['n_dup']} 条已去掉）\n")
    print("一、漏斗")
    for x in c["funnel"]:
        print(f"  {x['stage']:<6}{x['n']:>5} 人　环节转化 {fp(x['step']):>6}　累计 {fp(x['cum']):>6}")
    print("\n二、周期（天）")
    for x in c["cycles"]:
        print(f"  {x['name']:<10}平均 {d1(x['avg'])}　中位数 {d1(x['med'])}　样本 {x['n']}")
    print("\n三、按渠道")
    for r in c["channels"]:
        print(f"  {r['channel']}：投递 {r['n'][0]}、入职 {r['n'][5]}、入职率 {fp(r['conv_join'])}、费用 {money(r['cost'])}、单人入职成本 {money(r['per_join'])}")
    print("\n四、按岗位")
    for r in c["jobs"]:
        print(f"  {r['job']}：需求 {r['need'] if r['need'] is not None else '—'}、已入职 {r['joined']}、达成率 {fp(r['rate'])}"
              + (f"、开放 {r['open_days']} 天" if r["open_days"] is not None else "") + (f"　超期 {r['over_days']} 天" if r["overdue"] else ""))
    print(f"\n五、待跟进（卡住超过 {a.stale} 天）：{len(c['stale'])} 人")
    for s in c["stale"][:10]:
        print(f"  {s['x']['name']}（{s['x']['job']}）{s['at']} {s['days']} 天 → {s['todo']}")
    nb = sum(1 for p in d["prob"] if p[0] == "✘")
    if nb:
        print(f"\n✘ 数据问题 {nb} 条，先跑 check 看清楚")
    print(f"\n已生成：{xo}\n已生成：{do}")
    return 0


def cmd_check(a):
    d = load(a)
    validate(d, a)
    prob = d["prob"]
    print(f"招聘数据检查：候选人 {len(d['cands'])} 行；渠道费用 {len(d['costs'])} 行；岗位需求 {len(d['needs'])} 个")
    print("认出列：" + "、".join(ROLE_NAME[k] for k in ALIASES if k in d["cols"]))
    for lv, text in (("✘", "必须改：不改的话漏斗和周期算不准"), ("⚠", "留意")):
        items = [p for p in prob if p[0] == lv]
        print(f"\n{lv} {text}（{len(items)}）")
        for i, (_, where, what, fix) in enumerate(items, 1):
            print(f"  {i}. [{where}] {what}")
            print(f"     怎么改：{fix}")
    nb = sum(1 for p in prob if p[0] == "✘")
    print(f"\n合计：✘ {nb} 条，⚠ {sum(1 for p in prob if p[0] == '⚠')} 条")
    print("先把 ✘ 改掉再跑 funnel。" if nb else "✘ 没有；可以跑 funnel。")
    return 0


def cmd_sample(a):
    import random
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    rnd = random.Random(14)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out = hk.new_path(out_dir / "招聘数据.xlsx")
    wb = Workbook()
    fill = PatternFill("solid", fgColor="DCE6F1")

    def put(ws, rows, w=13):
        for r in rows:
            ws.append(r)
        for x in ws[1]:
            x.font, x.fill = Font(bold=True), fill
        for i in range(1, len(rows[0]) + 1):
            ws.column_dimensions[chr(64 + i)].width = w

    jobs = [("Java开发", "研发部"), ("产品经理", "产品部"), ("销售代表", "销售部"), ("UI设计师", "设计部")]
    chans = ["Boss直聘", "猎聘", "内推", "前程无忧", "校园招聘"]
    sur = "王李张刘陈杨赵黄周吴徐孙胡朱高林何郭马罗"
    giv = "伟芳娜敏静磊洋勇艳杰涛明超秀霞平刚桂英华"
    hdr = ["姓名", "岗位", "部门", "渠道", "投递日期", "初筛结果", "初筛日期", "面试日期", "面试结果", "复试日期",
           "复试结果", "offer日期", "offer结果", "入职日期"]
    rows = [hdr]
    start = date(2026, 10, 8)
    names = []
    while len(names) < 60:
        nm = sur[rnd.randrange(20)] + giv[rnd.randrange(20)] + ("" if rnd.random() < 0.4 else giv[rnd.randrange(20)])
        if nm not in names:
            names.append(nm)
    for i in range(60):
        name = names[i]
        job, dept = jobs[i % 4]
        ch = chans[rnd.randrange(5)]
        ap = start + timedelta(days=rnd.randrange(50))
        r = [name, job, dept, ch, ap] + [None] * 9
        u = rnd.random()
        if u < 0.4:
            r[5], r[6] = "不通过", ap + timedelta(days=rnd.randint(1, 3))
        else:
            sd = ap + timedelta(days=rnd.randint(1, 3))
            r[5], r[6] = "通过", sd
            if rnd.random() < 0.85:
                iv = sd + timedelta(days=rnd.randint(2, 6))
                r[7] = iv
                if rnd.random() < 0.55:
                    r[8] = "通过"
                    v2 = iv + timedelta(days=rnd.randint(2, 7))
                    r[9] = v2
                    if rnd.random() < 0.65:
                        r[10] = "通过"
                        od = v2 + timedelta(days=rnd.randint(1, 5))
                        r[11] = od
                        if rnd.random() < 0.8:
                            r[12] = "接受"
                            r[13] = od + timedelta(days=rnd.randint(7, 20))
                        else:
                            r[12] = "拒绝"
                    else:
                        r[10] = rnd.choice(["不通过", "待定"])
                else:
                    r[8] = rnd.choice(["不通过", "待定"])
        rows.append(r)
    # 让「已入职」日期不晚于统计日：超过 2026-12-05 的入职改成待入职
    for r in rows[1:]:
        if r[13] and r[13] > date(2026, 12, 5):
            r[13] = None
    # 故意埋的问题
    rows[3][7] = rows[3][4] - timedelta(days=5)            # 1 面试早于投递
    rows[3][5], rows[3][6] = "通过", None
    rows[6][8] = "还行吧"                                    # 2 结果值认不出
    rows[6][7] = rows[6][7] or rows[6][4] + timedelta(days=4)
    rows[9][11], rows[9][12] = None, None                   # 3 入职却没有 offer
    rows[9][5], rows[9][6], rows[9][13] = "通过", rows[9][4] + timedelta(days=2), rows[9][4] + timedelta(days=30)
    dup = list(rows[12][:4]) + [rows[12][4] + timedelta(days=3)] + [None] * 9
    rows.append(dup)                                        # 4 同人同岗重复投递
    rows[15][3] = None                                      # 5 渠道为空
    rows.append(["孙浩然", "数据分析师", "数据部", "猎聘", date(2026, 11, 2), "通过", date(2026, 11, 4), date(2026, 11, 9),
                 "通过", None, None, None, None, None])     # 6 岗位不在需求表
    ws = wb.active
    ws.title = "候选人"
    put(ws, rows)
    for row in ws.iter_rows(min_row=2):
        for x in row:
            if isinstance(x.value, date):
                x.number_format = "yyyy-mm-dd"
    ws = wb.create_sheet("渠道费用")
    put(ws, [["渠道", "期间", "费用"], ["Boss直聘", "2026-10", 3000], ["Boss直聘", "2026-11", 3000], ["猎聘", "2026-10", 4500],
             ["猎聘", "2026-11", 4500], ["前程无忧", "2026-10-11", 2400], ["内推", "2026-10-11", 4000], ["校园招聘", "2026-11", 8000]])
    ws = wb.create_sheet("岗位需求")
    put(ws, [["岗位", "部门", "需求人数", "开放日期", "期望到岗日"], ["Java开发", "研发部", 3, date(2026, 10, 1), date(2026, 12, 31)],
             ["产品经理", "产品部", 1, date(2026, 10, 1), date(2026, 11, 30)], ["销售代表", "销售部", 5, date(2026, 10, 1), date(2026, 11, 15)],
             ["UI设计师", "设计部", 1, date(2026, 10, 15), date(2026, 12, 31)]], 14)
    for row in ws.iter_rows(min_row=2):
        for x in row:
            if isinstance(x.value, date):
                x.number_format = "yyyy-mm-dd"
    wb.save(str(out))
    print(f"已生成：{out}")
    print(f"三张表：候选人（{len(rows) - 1} 行，4 个岗位、5 个渠道）、渠道费用（按月）、岗位需求（4 个岗位）")
    print("故意埋了 6 处问题：")
    print(f"  1. 第 4 行 {rows[3][0]}：面试日期早于投递日期")
    print(f"  2. 第 7 行 {rows[6][0]}：面试结果写「还行吧」，认不出")
    print(f"  3. 第 10 行 {rows[9][0]}：有入职日期，但没有 offer")
    print(f"  4. 最后第 2 行 {dup[0]}：和第 13 行同人同岗重复投递")
    print(f"  5. 第 16 行 {rows[15][0]}：渠道空着")
    print("  6. 最后一行 孙浩然：岗位「数据分析师」不在岗位需求表")
    print("\n接着跑：check 招聘数据.xlsx　和　funnel 招聘数据.xlsx --today 2026-12-05")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    for mod, pip, use in (("openpyxl", "openpyxl", "读写 Excel、画柱状图"), ("docx", "python-docx", "写 Word 周报")):
        try:
            m = __import__(mod)
            print(f"{pip} {getattr(m, '__version__', '')}：能{use}")
        except ImportError:
            ok = False
            print(f"{pip} 没装（{use}要用）：运行 pip install -r requirements.txt")
    mod = Path(getattr(hk, "__file__", ""))
    print(f"公共库 hk_route 能 import：{mod.name}（{mod.parent.name}/）")
    for fn in ("UserError", "new_path", "need_file", "run"):
        if not hasattr(hk, fn):
            ok = False
            print(f"公共库缺 {fn}，换一份新的 _common 再试")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="rf.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    for name, help_text in (("funnel", "漏斗分析：出 招聘漏斗.xlsx 和 招聘周报.docx"),
                            ("check", "查数据：日期顺序、结果值、入职没 offer、重复投递、渠道空、岗位不在需求表")):
        c = s.add_parser(name, help=help_text)
        c.add_argument("files", nargs="+", help="候选人表（渠道费用、岗位需求可以放同一个 Excel 的另外两张表）")
        c.add_argument("--cost", help="渠道费用表文件（渠道、期间、费用）")
        c.add_argument("--need", help="岗位需求表文件（岗位、需求人数、开放日期、期望到岗日）")
        if name == "funnel":
            c.add_argument("--today", help="统计日，默认今天，如 2026-12-05")
            c.add_argument("--stale", type=int, default=7, help="卡在某环节超过几天算待跟进，默认 7")
            c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("sample", help="造示例：招聘数据.xlsx（候选人、渠道费用、岗位需求），故意留 6 处问题")
    c.add_argument("--out-dir", help="存到哪个目录（默认当前目录）")
    return hk.run(p, {"funnel": cmd_funnel, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
