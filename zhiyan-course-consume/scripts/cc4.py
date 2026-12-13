"""培训课消与退费：读课包表（学员、电话、课程、购买日、购买课时、赠送课时、实付金额、有效期至、状态）
和上课记录（学员、课程、上课日期、课时数、老师、签到），算实际单价、已消课时、剩余课时和剩余金额、
按月课消收入确认、到期未消 / 即将到期 / 长期未上课预警；按实际单价、原价扣已上课、扣手续费三种规则
测算退费。出课消台账 Excel 和退费测算单 Excel。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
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

DISCLAIM = ("课消和退费只按表里的课时、金额和签到算；退费以报名合同（协议）约定的规则为准，"
            "测算单需机构和学员（家长）双方核对签字后才算数。")

SOON_DAYS = 30
IDLE_DAYS = 30

PKG_ALIASES = {
    "student": ("学员", "学员姓名", "姓名", "学生", "学生姓名", "孩子姓名", "学员名"),
    "phone": ("电话", "手机", "手机号", "联系电话", "家长电话", "手机号码"),
    "course": ("课程", "课程名称", "科目", "课包", "课程包", "课包名称", "班型"),
    "buy_date": ("购买日", "购买日期", "报名日期", "报名日", "缴费日期", "签约日期", "购课日期"),
    "buy_h": ("购买课时", "购买课时数", "总课时", "报名课时", "购课课时", "合同课时"),
    "gift_h": ("赠送课时", "赠送课时数", "赠课", "赠送", "赠课课时"),
    "paid": ("实付金额", "实付", "实收金额", "实收", "缴费金额", "合同金额", "金额", "实付款"),
    "expire": ("有效期至", "有效期", "到期日", "到期日期", "截止日期", "有效期截止", "有效截止日"),
    "status": ("状态", "课包状态", "学员状态"),
    "list_price": ("原价", "原价单价", "标准单价", "课时原价", "单节原价", "原单价"),
}
PKG_ORDER = ["student", "phone", "course", "buy_date", "gift_h", "buy_h", "paid", "expire", "status", "list_price"]
PKG_NAME = {"student": "学员", "phone": "电话", "course": "课程", "buy_date": "购买日", "buy_h": "购买课时",
            "gift_h": "赠送课时", "paid": "实付金额", "expire": "有效期至", "status": "状态", "list_price": "原价"}

REC_ALIASES = {
    "student": PKG_ALIASES["student"],
    "course": PKG_ALIASES["course"],
    "date": ("上课日期", "上课日", "上课时间", "课程日期", "日期", "签到日期"),
    "hours": ("课时数", "课时", "消耗课时", "扣课时", "课时消耗", "扣除课时", "本次课时"),
    "teacher": ("老师", "授课老师", "教师", "任课老师", "上课老师", "主讲"),
    "sign": ("签到", "签到状态", "是否签到", "出勤", "出勤状态", "考勤"),
}
REC_ORDER = ["student", "course", "date", "hours", "teacher", "sign"]
REC_NAME = {"student": "学员", "course": "课程", "date": "上课日期", "hours": "课时数", "teacher": "老师", "sign": "签到"}

SIGN_YES = {"是", "已签到", "签到", "出勤", "到", "已到", "√", "✓", "✔", "y", "yes", "1", "true", "正常", "上课"}
SIGN_NO = {"否", "未签到", "未到", "缺勤", "旷课", "没来", "×", "✗", "n", "no", "0", "false", "缺课"}
SIGN_LEAVE = {"请假", "假", "病假", "事假", "已请假"}

ST_CLOSED = ("已退费", "退费", "已结课", "结课", "完结", "已完结", "作废")

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
EXCEL_EPOCH = date(1899, 12, 30)


# ---------- 读表 ----------

def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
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


def score(cols, kind):
    if kind == "pkg":
        need = ("student", "course", "buy_h", "paid")
        bonus = sum(1 for r in ("gift_h", "expire", "buy_date") if r in cols)
    else:
        need = ("student", "course", "date", "hours")
        bonus = 2 * ("sign" in cols) + ("teacher" in cols)
    return sum(3 for r in need if r in cols) + bonus


def find_header(rows, kind):
    aliases, order = (PKG_ALIASES, PKG_ORDER) if kind == "pkg" else (REC_ALIASES, REC_ORDER)
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, aliases, order)
        sc = score(cols, kind)
        if sc > best[0]:
            best = (sc, i, cols)
    return best


def open_book(f):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        import csv
        import io
        text = hk.read_text(f)
        head = text[:4000]
        delim = "\t" if head.count("\t") > head.count(",") else ","
        return [("CSV", [list(r) for r in csv.reader(io.StringIO(text), delimiter=delim)])]
    if suffix == ".xls":
        raise hk.UserError("老的 .xls 打不开：用 Excel 或 WPS 打开，另存为 .xlsx 再跑")
    try:
        from openpyxl import load_workbook
        wb = load_workbook(str(f), data_only=True, read_only=True)
    except ImportError:
        raise hk.UserError("没装 openpyxl：运行 pip install -r requirements.txt")
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"这个 Excel 打不开（{type(e).__name__}）：确认没加密、不是 .xls 改了后缀")
    try:
        out = []
        for name in wb.sheetnames:
            rows = [list(r) for r in wb[name].iter_rows(values_only=True)]
            if rows:
                out.append((name, rows[:20000]))
        if not out:
            raise hk.UserError("这个 Excel 是空的")
        return out
    finally:
        wb.close()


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


def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "").replace("￥", "").replace("¥", "")
    s = s.replace(" ", "").replace("　", "").replace("元", "").replace("课时", "").replace("节", "")
    if not s or s in ("-", "—", "/", "无", "N/A", "--"):
        return None
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)", s)
    return float(m.group(1)) if m else None


def txt(v):
    return re.sub(r"\s+", " ", str(v if v is not None else "")).strip()


def key(s):
    return unicodedata.normalize("NFKC", s or "").replace(" ", "").lower()


def sign_kind(v):
    s = key(txt(v))
    if not s:
        return "empty"
    if s in SIGN_YES:
        return "yes"
    if s in SIGN_LEAVE:
        return "leave"
    if s in SIGN_NO:
        return "no"
    return "?"


def fmt_d(d):
    return "" if d is None else d.isoformat()


def fh(x):
    """课时显示：整数不带小数"""
    if x is None:
        return ""
    return f"{x:g}" if abs(x - round(x)) > 1e-9 else str(int(round(x)))


def money(x):
    return "—" if x is None else f"{x:,.2f}"


def r2(x):
    return None if x is None else round(x + 1e-9, 2)


def parse_ratio(s):
    if s is None:
        return 0.0
    t = str(s).strip().replace("％", "%")
    pct = t.endswith("%")
    t = t.rstrip("%")
    try:
        x = float(t)
    except ValueError:
        raise hk.UserError(f"--fee 写的是「{s}」，认不出：写 10%、10 或 0.1 都行")
    if pct or x > 1:
        x /= 100
    if not 0 <= x < 1:
        raise hk.UserError("--fee 手续费比例要在 0 到 100% 之间")
    return x


def base_date(a):
    t = getattr(a, "today", None)
    if not t:
        return date.today()
    d = parse_date(t)
    if not d:
        raise hk.UserError(f"--today 写的是「{t}」，认不出：写成 2026-12-06")
    return d


def load_tables(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    sheets = open_book(f)
    pk = max(((find_header(rows, "pkg"), name, rows) for name, rows in sheets), key=lambda x: x[0][0])
    (psc, phr, pcols), pname, prows = pk
    if psc < 12:
        raise hk.UserError("没找到课包表：要有 学员、课程、购买课时、实付金额 这几列（表头放在前几行）")
    if getattr(a, "records", None):
        rf = hk.need_file(a.records, ".xlsx", ".xlsm", ".csv")
        rsheets = [(f"{rf.name}/{n}", r) for n, r in open_book(rf)]
    else:
        rsheets = [(n, r) for n, r in sheets if n != pname]
    rec = None
    if rsheets:
        rec = max(((find_header(rows, "rec"), name, rows) for name, rows in rsheets), key=lambda x: x[0][0])
        if rec[0][0] < 12:
            rec = None
    if rec is None:
        raise hk.UserError("没找到上课记录：同一个 Excel 里加一张表（学员、课程、上课日期、课时数、老师、签到），"
                           "或者用 --records 指定上课记录文件")
    (_, rhr, rcols), rname, rrows = rec

    pkgs = []
    for i, r in enumerate(prows[phr + 1:], start=phr + 2):
        def g(role):
            j = pcols.get(role)
            return r[j] if j is not None and j < len(r) else None
        if not any(txt(x) for x in r):
            continue
        p = {"row": i, "student": txt(g("student")), "phone": txt(g("phone")), "course": txt(g("course")),
             "buy_raw": g("buy_date"), "exp_raw": g("expire"),
             "buy_date": parse_date(g("buy_date")), "expire": parse_date(g("expire")),
             "buy_h": to_num(g("buy_h")), "gift_h": to_num(g("gift_h")) or 0.0,
             "paid": to_num(g("paid")), "status": txt(g("status")), "list_price": to_num(g("list_price"))}
        if not p["student"] and not p["course"]:
            continue
        p["unit"] = (p["paid"] / p["buy_h"]) if p["paid"] is not None and p["buy_h"] else None
        p["closed"] = any(s in p["status"] for s in ST_CLOSED)
        pkgs.append(p)
    recs = []
    for i, r in enumerate(rrows[rhr + 1:], start=rhr + 2):
        def g(role):
            j = rcols.get(role)
            return r[j] if j is not None and j < len(r) else None
        if not any(txt(x) for x in r):
            continue
        d = {"row": i, "student": txt(g("student")), "course": txt(g("course")), "date_raw": g("date"),
             "date": parse_date(g("date")), "hours": to_num(g("hours")), "teacher": txt(g("teacher")) or "（未填）",
             "sign_raw": txt(g("sign")), "sign": sign_kind(g("sign")) if "sign" in rcols else "yes"}
        if not d["student"] and not d["course"]:
            continue
        recs.append(d)
    if not pkgs:
        raise hk.UserError(f"课包表「{pname}」里没有数据行")
    return {"file": f, "pname": pname, "rname": rname, "pcols": pcols, "rcols": rcols, "pkgs": pkgs, "recs": recs}


# ---------- 计算 ----------

def compute(t, today, gift_first=False, leave_deduct=False, idle=IDLE_DAYS, soon=SOON_DAYS):
    pkgs, recs = t["pkgs"], t["recs"]
    groups = {}
    for p in pkgs:
        p.update(used_paid=0.0, used_gift=0.0, over=0.0, used=0.0, last=None, n_leave=0, recs=[])
        groups.setdefault((key(p["student"]), key(p["course"])), []).append(p)
    for g in groups.values():
        g.sort(key=lambda p: (p["buy_date"] or date.min, p["row"]))
    for d in sorted(recs, key=lambda d: (d["date"] or date.min, d["row"])):
        d.update(pkg=None, paid_h=0.0, gift_h=0.0, over_h=0.0, rev=0.0, counted=False)
        g = groups.get((key(d["student"]), key(d["course"])))
        if not g:
            continue
        counted = d["sign"] == "yes" or (leave_deduct and d["sign"] == "leave")
        h = d["hours"] if d["hours"] and d["hours"] > 0 else 0.0
        live = [p for p in g if (p["buy_h"] or 0) + p["gift_h"] - p["used"] > 1e-9]
        p = live[0] if live else g[-1]
        d["pkg"] = p
        p["recs"].append(d)
        if d["sign"] == "leave":
            p["n_leave"] += 1
        if d["date"] and (d["sign"] in ("yes", "leave")) and (p["last"] is None or d["date"] > p["last"]):
            p["last"] = d["date"]
        if not counted or h <= 0:
            continue
        d["counted"] = True
        paid_rem = max((p["buy_h"] or 0) - p["used_paid"], 0)
        gift_rem = max(p["gift_h"] - p["used_gift"], 0)
        left = h
        order = (("gift", gift_rem), ("paid", paid_rem)) if gift_first else (("paid", paid_rem), ("gift", gift_rem))
        for kind, rem in order:
            take = min(left, rem)
            if take > 0:
                d[f"{kind}_h"] += take
                p[f"used_{kind}"] += take
                left -= take
        d["over_h"] = left
        p["over"] += left
        p["used"] += h
        d["rev"] = d["paid_h"] * (p["unit"] or 0)
    for p in pkgs:
        total = (p["buy_h"] or 0) + p["gift_h"]
        p["total"] = total
        p["rem_paid"] = max((p["buy_h"] or 0) - p["used_paid"], 0)
        p["rem_gift"] = max(p["gift_h"] - p["used_gift"], 0)
        p["rem"] = p["rem_paid"] + p["rem_gift"]
        p["rem_amt"] = p["rem_paid"] * (p["unit"] or 0)
        p["consumed_amt"] = p["used_paid"] * (p["unit"] or 0)
        p["warn"] = []
        if p["closed"]:
            continue
        if p["rem"] > 1e-9 and p["expire"]:
            gap = (p["expire"] - today).days
            if gap < 0:
                p["warn"].append(("到期未消", f"有效期 {fmt_d(p['expire'])} 已过 {-gap} 天，还剩 {fh(p['rem'])} 课时",
                                  "按协议处理：延期、转课或结课确认收入；先和学员（家长）沟通"))
            elif gap <= soon:
                p["warn"].append(("即将到期", f"{gap} 天后到期（{fmt_d(p['expire'])}），还剩 {fh(p['rem'])} 课时",
                                  "提醒学员抓紧排课，或者提前谈延期"))
        if p["rem"] > 1e-9 and not any(w[0] == "到期未消" for w in p["warn"]):
            last = p["last"] or p["buy_date"]
            if last and (today - last).days > idle:
                what = f"上次上课 {fmt_d(p['last'])}" if p["last"] else f"购买 {fmt_d(p['buy_date'])} 后一次没上"
                p["warn"].append(("长期未上课", f"{what}，已 {(today - last).days} 天没来，还剩 {fh(p['rem'])} 课时",
                                  "回访：问清是排课冲突还是想退，早沟通少纠纷"))
    return pkgs


def monthly(recs):
    mon = {}
    for d in recs:
        if not d.get("counted") or not d["date"]:
            continue
        m = d["date"].strftime("%Y-%m")
        k = (m, d["course"])
        x = mon.setdefault(k, {"hours": 0.0, "paid_h": 0.0, "gift_h": 0.0, "over_h": 0.0, "rev": 0.0, "n": 0})
        x["hours"] += d["paid_h"] + d["gift_h"] + d["over_h"]
        x["paid_h"] += d["paid_h"]
        x["gift_h"] += d["gift_h"]
        x["over_h"] += d["over_h"]
        x["rev"] += d["rev"]
        x["n"] += 1
    return mon


def by_teacher(recs):
    out = {}
    for d in recs:
        if not d["date"]:
            continue
        m = d["date"].strftime("%Y-%m")
        x = out.setdefault((d["teacher"], m), {"n": 0, "yes": 0, "leave": 0, "no": 0, "hours": 0.0, "rev": 0.0,
                                               "students": set()})
        x["n"] += 1
        if d["sign"] in ("yes", "leave", "no"):
            x[d["sign"]] += 1
        if d.get("counted"):
            x["hours"] += d["hours"] or 0
            x["rev"] += d["rev"]
        x["students"].add(d["student"])
    return out


def validate(t, today):
    pkgs, recs = t["pkgs"], t["recs"]
    prob = []

    def add(lv, where, what, fix):
        prob.append((lv, where, what, fix))

    idx = {}
    names = {}
    for p in pkgs:
        idx.setdefault((key(p["student"]), key(p["course"])), []).append(p)
        names.setdefault(key(p["student"]), set()).add(p["course"])
    for p in pkgs:
        w = f"课包第 {p['row']} 行 {p['student'] or '（没写学员）'}/{p['course'] or '（没写课程）'}"
        if not p["student"]:
            add("✘", w, "缺学员姓名", "每个课包都要写学员，上课记录靠学员 + 课程对上课包")
        if not p["course"]:
            add("✘", w, "缺课程", "写上课程名，和上课记录里的写法保持一致")
        if p["buy_h"] is None or p["buy_h"] <= 0:
            add("✘", w, f"购买课时是「{fh(p['buy_h']) or '空'}」", "购买课时要写正数：实际单价 = 实付 ÷ 购买课时")
        if p["paid"] is None:
            add("✘", w, "实付金额没填", "补上实付金额：课消收入和退费都靠它")
        elif p["paid"] <= 0:
            add("✘", w, f"实付金额是 {money(p['paid'])}，不是正数",
                "核对收款记录：全额赠送的课包实付写 0 会让单价为 0，课消不产生收入；负数一定是写错了")
        if p["gift_h"] < 0:
            add("✘", w, f"赠送课时是 {fh(p['gift_h'])}，是负数", "赠送课时只能是 0 或正数")
        if p["buy_raw"] not in (None, "") and p["buy_date"] is None:
            add("✘", w, f"购买日认不出：{p['buy_raw']}", "改成 2026-09-01 这样的日期")
        if p["exp_raw"] not in (None, "") and p["expire"] is None:
            add("✘", w, f"有效期认不出：{p['exp_raw']}", "改成 2027-08-31 这样的日期")
        if p["buy_date"] and p["expire"] and p["expire"] < p["buy_date"]:
            add("✘", w, f"有效期 {fmt_d(p['expire'])} 早于购买日 {fmt_d(p['buy_date'])}",
                "多半是年份写错；到期预警按有效期算，倒挂会误报到期未消")
        if p["buy_date"] is None and p["buy_raw"] in (None, ""):
            add("⚠", w, "没填购买日", "补上购买日：查上课早于购买、长期未上课都要用")
        if p["expire"] is None and p["exp_raw"] in (None, ""):
            add("·", w, "没填有效期", "没有有效期就不做到期预警；协议有约定的补上")
        if p.get("used") is not None and p["over"] > 1e-9:
            add("✘", w, f"已消 {fh(p['used'])} 课时，超过总课时 {fh(p['total'])}（多 {fh(p['over'])}）",
                "核对上课记录是否多记、或者学员是否续了新课包没录；超出的课时不确认收入")
    for d in recs:
        w = f"上课记录第 {d['row']} 行 {d['student'] or '（没写学员）'}/{d['course'] or '（没写课程）'}"
        g = idx.get((key(d["student"]), key(d["course"])))
        if not g:
            if key(d["student"]) in names:
                add("✘", w, f"课包里有这个学员，但没有「{d['course']}」这门课（课包里是："
                    f"{'、'.join(sorted(names[key(d['student'])]))}）", "课程名写法统一，或者补录这门课的课包")
            else:
                add("✘", w, "课包里找不到这个学员", "多半是名字写错（同音字、多空格）；改成和课包表一致，或者补录课包")
        if d["date_raw"] not in (None, "") and d["date"] is None:
            add("✘", w, f"上课日期认不出：{d['date_raw']}", "改成 2026-10-12 这样的日期")
        elif d["date"] is None:
            add("✘", w, "缺上课日期", "补上上课日期：按月确认课消收入要用")
        if d["hours"] is None or d["hours"] <= 0:
            add("✘", w, f"课时数是「{fh(d['hours']) or '空'}」", "课时数写正数，比如 1、1.5、2")
        if d["sign"] == "?":
            add("✘", w, f"签到写的是「{d['sign_raw']}」，认不出", "签到只写：是 / 否 / 请假")
        elif d["sign"] == "empty":
            add("⚠", w, "签到没填，按没来处理（不扣课时）", "补上：是 / 否 / 请假")
        if g and d["date"]:
            first = min((p["buy_date"] for p in g if p["buy_date"]), default=None)
            if first and d["date"] < first:
                add("✘", w, f"上课日期 {fmt_d(d['date'])} 早于购买日 {fmt_d(first)}",
                    "先上课后缴费的，把购买日改成实际缴费日；否则多半是日期写错")
        if d["date"] and d["date"] > today:
            add("⚠", w, f"上课日期 {fmt_d(d['date'])} 在基准日之后", "排课计划别混进上课记录；确实已上的检查日期")
    seen = {}
    for d in recs:
        if d["sign"] == "yes" and d["date"]:
            seen.setdefault((key(d["student"]), d["date"], key(d["course"])), []).append(d)
    for (_, dd, _), ds in seen.items():
        if len(ds) > 1:
            add("✘", f"上课记录第 {'、'.join(str(x['row']) for x in ds)} 行 {ds[0]['student']}/{ds[0]['course']}",
                f"同一天（{fmt_d(dd)}）同一门课重复签到 {len(ds)} 次",
                "确认是不是重复录入；一天真上了两节，合并成一行写课时数 2")
    order = {"✘": 0, "⚠": 1, "·": 2}
    prob.sort(key=lambda p: order[p[0]])
    return prob


def refund_calc(p, rule, list_price, fee):
    """返回（退费金额, 计算过程）"""
    unit = p["unit"] or 0
    used_h = p["used_paid"] + p["used_gift"] + p["over"]
    if rule == "actual":
        amt = p["rem_paid"] * unit
        steps = [f"实际单价 = 实付 {money(p['paid'])} ÷ 购买课时 {fh(p['buy_h'])} = {money(unit)}",
                 f"剩余购买课时 = {fh(p['buy_h'])} − 已消购买课时 {fh(p['used_paid'])} = {fh(p['rem_paid'])}",
                 f"退费 = 剩余购买课时 {fh(p['rem_paid'])} × 实际单价 {money(unit)} = {money(r2(amt))}"]
    elif rule == "list":
        lp = list_price if list_price is not None else p["list_price"]
        if lp is None:
            raise hk.UserError("按原价扣回要给原价：加 --list-price 200，或者在课包表加一列「原价」")
        amt = max((p["paid"] or 0) - used_h * lp, 0)
        steps = [f"已上课时 = {fh(used_h)}（含赠送 {fh(p['used_gift'])}），按原价 {money(lp)} 扣回 = {money(used_h * lp)}",
                 f"退费 = 实付 {money(p['paid'])} − {money(used_h * lp)} = {money(r2(amt))}"
                 + ("（扣回超过实付，按 0 计）" if (p["paid"] or 0) - used_h * lp < 0 else "")]
    else:
        rem_amt = p["rem_paid"] * unit
        amt = rem_amt * (1 - fee)
        steps = [f"实际单价 = 实付 {money(p['paid'])} ÷ 购买课时 {fh(p['buy_h'])} = {money(unit)}",
                 f"剩余金额 = 剩余购买课时 {fh(p['rem_paid'])} × {money(unit)} = {money(r2(rem_amt))}",
                 f"手续费 = {money(r2(rem_amt))} × {fee * 100:g}% = {money(r2(rem_amt * fee))}",
                 f"退费 = {money(r2(rem_amt))} − {money(r2(rem_amt * fee))} = {money(r2(amt))}"]
    if p["rem_gift"] > 0:
        steps.append(f"剩余赠送课时 {fh(p['rem_gift'])} 不折现，退费后作废")
    return r2(amt), steps


# ---------- 打印 ----------

def dw(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n, right=False):
    s = "" if s is None else str(s)
    k = max(n - dw(s), 0)
    return " " * k + s if right else s + " " * k


def print_table(head, rows):
    widths = [max([dw(h)] + [dw(r[i]) for r in rows]) for i, h in enumerate(head)]
    print("  " + "  ".join(pad(h, widths[i]) for i, h in enumerate(head)))
    print("  " + "  ".join("-" * w for w in widths))
    for r in rows:
        print("  " + "  ".join(pad(v, widths[i], right=bool(re.fullmatch(r"-?[\d,.]+", str(v))))
                               for i, v in enumerate(r)))


# ---------- Excel ----------

def _styles():
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    thin = Side(style="thin", color="999999")
    return {"head": PatternFill("solid", fgColor="DCE6F1"), "red": PatternFill("solid", fgColor="FFC7CE"),
            "yellow": PatternFill("solid", fgColor="FFEB9C"), "grey": PatternFill("solid", fgColor="EDEDED"),
            "bold": Font(bold=True), "title": Font(bold=True, size=14), "wrap": Alignment(wrap_text=True, vertical="top"),
            "center": Alignment(horizontal="center", vertical="center"),
            "border": Border(left=thin, right=thin, top=thin, bottom=thin)}


def put_table(ws, top, head, rows, widths, money_cols=(), st=None):
    from openpyxl.utils import get_column_letter
    for j, h in enumerate(head, 1):
        c = ws.cell(top, j, h)
        c.font, c.fill, c.alignment = st["bold"], st["head"], st["center"]
    for i, r in enumerate(rows, top + 1):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j in money_cols and isinstance(v, (int, float)):
                c.number_format = "#,##0.00"
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = ws.cell(top + 1, 1)


def ledger_xlsx(out, t, pkgs, today, opts):
    from openpyxl import Workbook
    st = _styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "学员课包明细"
    ws["A1"] = f"课消台账　基准日 {today.isoformat()}　{opts}"
    ws["A1"].font = st["bold"]
    head = ["学员", "电话", "课程", "购买日", "有效期至", "状态", "购买课时", "赠送课时", "总课时", "实付金额",
            "实际单价", "已消课时", "其中购买", "其中赠送", "超出课时", "剩余购买", "剩余赠送", "剩余课时",
            "已确认收入", "剩余金额", "上次上课", "请假次数", "预警"]
    rows = []
    for p in pkgs:
        rows.append([p["student"], p["phone"], p["course"], fmt_d(p["buy_date"]), fmt_d(p["expire"]), p["status"],
                     p["buy_h"], p["gift_h"], p["total"], p["paid"], r2(p["unit"]), p["used"], p["used_paid"],
                     p["used_gift"], p["over"] or None, p["rem_paid"], p["rem_gift"], p["rem"],
                     r2(p["consumed_amt"]), r2(p["rem_amt"]), fmt_d(p["last"]), p["n_leave"] or None,
                     "；".join(w[0] for w in p["warn"])])
    put_table(ws, 2, head, rows, [10, 13, 12, 11, 11, 8, 8, 8, 7, 11, 9, 8, 8, 8, 8, 8, 8, 8, 11, 11, 11, 7, 18],
              money_cols=(10, 11, 19, 20), st=st)
    n = len(rows)
    tr = 3 + n
    ws.cell(tr, 1, "合计").font = st["bold"]
    from openpyxl.utils import get_column_letter
    for j in (7, 8, 9, 10, 12, 13, 14, 15, 16, 17, 18, 19, 20):
        L = get_column_letter(j)
        c = ws.cell(tr, j, f"=SUM({L}3:{L}{tr - 1})")
        c.font = st["bold"]
        if j in (10, 19, 20):
            c.number_format = "#,##0.00"
    for i, p in enumerate(pkgs, 3):
        kinds = [w[0] for w in p["warn"]]
        fill = st["red"] if "到期未消" in kinds else st["yellow"] if kinds else st["grey"] if p["closed"] else None
        if fill:
            ws.cell(i, 23).fill = fill
        if p["over"] > 1e-9:
            ws.cell(i, 15).fill = st["red"]
    ws.cell(tr + 2, 1, "实际单价 = 实付金额 ÷ 购买课时；已确认收入 = 已消购买课时 × 实际单价；"
                       "剩余金额 = 剩余购买课时 × 实际单价；赠送课时单价为 0。")

    ws2 = wb.create_sheet("月度课消收入")
    mon = monthly(t["recs"])
    months = sorted({m for m, _ in mon})
    courses = sorted({c for _, c in mon})
    rows = []
    for m in months:
        for c in courses:
            x = mon.get((m, c))
            if x:
                rows.append([m, c, x["n"], x["hours"], x["paid_h"], x["gift_h"], x["over_h"] or None, r2(x["rev"])])
    put_table(ws2, 1, ["月份", "课程", "签到人次", "消耗课时", "其中购买", "其中赠送", "超出总课时", "课消收入确认"],
              rows, [10, 14, 9, 9, 9, 9, 10, 14], money_cols=(8,), st=st)
    r = len(rows) + 3
    ws2.cell(r, 1, "按月汇总").font = st["bold"]
    r += 1
    for j, h in enumerate(["月份", "消耗课时", "其中购买", "其中赠送", "超出总课时", "课消收入确认"], 1):
        c = ws2.cell(r, j, h)
        c.font, c.fill = st["bold"], st["head"]
    for m in months:
        r += 1
        xs = [v for (mm, _), v in mon.items() if mm == m]
        ws2.cell(r, 1, m)
        ws2.cell(r, 2, sum(x["hours"] for x in xs))
        ws2.cell(r, 3, sum(x["paid_h"] for x in xs))
        ws2.cell(r, 4, sum(x["gift_h"] for x in xs))
        ws2.cell(r, 5, sum(x["over_h"] for x in xs) or None)
        c = ws2.cell(r, 6, r2(sum(x["rev"] for x in xs)))
        c.number_format = "#,##0.00"
    ws2.cell(r + 2, 1, "课消收入确认 = 当月消耗的购买课时 × 该课包实际单价；赠送课时和超出总课时的部分不确认收入。")

    ws3 = wb.create_sheet("预警清单")
    rows = []
    rank = {"到期未消": 0, "即将到期": 1, "长期未上课": 2}
    for p in pkgs:
        for kind, what, fix in p["warn"]:
            rows.append([kind, p["student"], p["phone"], p["course"], fmt_d(p["expire"]), p["rem"], r2(p["rem_amt"]),
                         fmt_d(p["last"]), what, fix])
    rows.sort(key=lambda x: (rank.get(x[0], 9), -(x[6] or 0)))
    put_table(ws3, 1, ["类型", "学员", "电话", "课程", "有效期至", "剩余课时", "剩余金额", "上次上课", "情况", "建议"],
              rows, [11, 10, 13, 12, 11, 8, 11, 11, 40, 40], money_cols=(7,), st=st)
    for i, x in enumerate(rows, 2):
        ws3.cell(i, 1).fill = st["red"] if x[0] == "到期未消" else st["yellow"]

    ws4 = wb.create_sheet("按老师课时")
    bt = by_teacher(t["recs"])
    rows = [[tch, m, x["n"], x["yes"], x["leave"], x["no"], x["hours"], len(x["students"]), r2(x["rev"])]
            for (tch, m), x in sorted(bt.items())]
    put_table(ws4, 1, ["老师", "月份", "上课记录", "签到", "请假", "未到", "扣课时", "学员数", "对应课消收入"], rows,
              [10, 10, 9, 7, 7, 7, 9, 8, 14], money_cols=(9,), st=st)
    ws4.cell(len(rows) + 3, 1, "扣课时只算签到“是”（开了 --leave-deduct 时请假也算）；可以拿来对老师课时费。")
    ws4.cell(len(rows) + 4, 1, DISCLAIM)
    wb.save(str(out))


def refund_xlsx(out, people, rule_name, today):
    from openpyxl import Workbook
    st = _styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "汇总"
    rows = []
    for name, items in people:
        for p, amt, _ in items:
            rows.append([name, p["phone"], p["course"], fh(p["rem_paid"]), fh(p["rem_gift"]), r2(p["rem_amt"]), amt])
    put_table(ws, 1, ["学员", "电话", "课程", "剩余购买课时", "剩余赠送课时", "剩余金额", "退费测算"], rows,
              [10, 13, 14, 11, 11, 12, 12], money_cols=(6, 7), st=st)
    r = len(rows) + 2
    ws.cell(r, 1, "合计").font = st["bold"]
    c = ws.cell(r, 7, f"=SUM(G2:G{r - 1})")
    c.number_format, c.font = "#,##0.00", st["bold"]
    ws.cell(r + 2, 1, f"规则：{rule_name}　测算日期 {today.isoformat()}")
    used = {"汇总"}
    for name, items in people:
        sn = re.sub(r"[\\/*?:\[\]]", "", name)[:28] or "学员"
        base, k = sn, 2
        while sn in used:
            sn = f"{base}{k}"
            k += 1
        used.add(sn)
        s = wb.create_sheet(sn)
        s.page_setup.paperSize = s.PAPERSIZE_A4
        s.page_setup.orientation = "landscape"
        s.page_setup.fitToWidth = 1
        s.page_setup.fitToHeight = 0
        s.sheet_properties.pageSetUpPr.fitToPage = True
        s.merge_cells("A1:L1")
        s["A1"] = "退 费 测 算 单"
        s["A1"].font, s["A1"].alignment = st["title"], st["center"]
        s["A2"] = f"学员：{name}"
        s["E2"] = f"电话：{items[0][0]['phone'] or ''}"
        s["I2"] = f"测算日期：{today.isoformat()}"
        s["A3"] = f"退费规则：{rule_name}"
        head = ["课程", "购买日", "有效期至", "购买课时", "赠送课时", "实付金额", "实际单价", "已上课时",
                "剩余购买", "剩余赠送", "剩余金额", "退费金额"]
        for j, h in enumerate(head, 1):
            c = s.cell(5, j, h)
            c.font, c.fill, c.alignment, c.border = st["bold"], st["head"], st["center"], st["border"]
        r = 6
        for p, amt, _ in items:
            vals = [p["course"], fmt_d(p["buy_date"]), fmt_d(p["expire"]), p["buy_h"], p["gift_h"], p["paid"],
                    r2(p["unit"]), p["used"], p["rem_paid"], p["rem_gift"], r2(p["rem_amt"]), amt]
            for j, v in enumerate(vals, 1):
                c = s.cell(r, j, v)
                c.border = st["border"]
                if j in (6, 7, 11, 12):
                    c.number_format = "#,##0.00"
            r += 1
        s.cell(r, 11, "退费合计").font = st["bold"]
        c = s.cell(r, 12, r2(sum(a for _, a, _ in items)))
        c.number_format, c.font = "#,##0.00", st["bold"]
        r += 2
        s.cell(r, 1, "计算过程").font = st["bold"]
        for p, amt, steps in items:
            r += 1
            s.cell(r, 1, f"【{p['course']}】").font = st["bold"]
            for x in steps:
                r += 1
                s.cell(r, 2, x)
        r += 2
        s.cell(r, 1, "说明：" + DISCLAIM)
        r += 3
        s.cell(r, 1, "学员（家长）签字：")
        s.cell(r, 6, "机构经办人：")
        s.cell(r, 10, "日期：")
        widths = [14, 11, 11, 9, 9, 11, 9, 9, 9, 9, 11, 12]
        from openpyxl.utils import get_column_letter
        for j, w in enumerate(widths, 1):
            s.column_dimensions[get_column_letter(j)].width = w
    wb.save(str(out))


# ---------- 命令 ----------

def _opts_text(a):
    return "，".join(["先消赠送课时" if a.gift_first else "先消购买课时",
                     "请假扣课时" if a.leave_deduct else "请假不扣"])


def _prepare(a):
    t = load_tables(a)
    today = base_date(a)
    pkgs = compute(t, today, a.gift_first, a.leave_deduct, getattr(a, "idle", IDLE_DAYS), getattr(a, "soon", SOON_DAYS))
    return t, today, pkgs


def _head(t, today):
    print(f"读到：课包表「{t['pname']}」{len(t['pkgs'])} 个课包，上课记录「{t['rname']}」{len(t['recs'])} 条　"
          f"基准日 {today.isoformat()}")
    print("课包认出：" + "、".join(PKG_NAME[r] for r in PKG_ORDER if r in t["pcols"]))
    print("记录认出：" + "、".join(REC_NAME[r] for r in REC_ORDER if r in t["rcols"]))


def cmd_ledger(a):
    t, today, pkgs = _prepare(a)
    _head(t, today)
    out_dir = Path(a.out_dir or ".")
    out = hk.new_path(out_dir / "课消台账.xlsx")
    ledger_xlsx(out, t, pkgs, today, _opts_text(a))
    paid = sum(p["paid"] or 0 for p in pkgs)
    conf = sum(p["consumed_amt"] for p in pkgs)
    rem = sum(p["rem_amt"] for p in pkgs if not p["closed"])
    print(f"\n口径：{_opts_text(a)}；即将到期 {a.soon} 天内，长期未上课 {a.idle} 天")
    print(f"\n一、合计：实付 {money(paid)}，已确认课消收入 {money(conf)}，未消余额（预收）{money(rem)}")
    mon = monthly(t["recs"])
    rows = []
    for m in sorted({m for m, _ in mon}):
        xs = [v for (mm, _), v in mon.items() if mm == m]
        rows.append([m, fh(sum(x["hours"] for x in xs)), fh(sum(x["paid_h"] for x in xs)),
                     fh(sum(x["gift_h"] for x in xs)), fh(sum(x["over_h"] for x in xs)), money(sum(x["rev"] for x in xs))])
    print("\n二、按月课消收入确认")
    if rows:
        print_table(["月份", "消耗课时", "购买", "赠送", "超出", "确认收入"], rows)
    warns = [(w, p) for p in pkgs for w in p["warn"]]
    print(f"\n三、预警 {len(warns)} 条")
    for kind in ("到期未消", "即将到期", "长期未上课"):
        xs = [(w, p) for w, p in warns if w[0] == kind]
        if xs:
            print(f"  {kind} {len(xs)}：" + "；".join(f"{p['student']}/{p['course']} 剩 {fh(p['rem'])} 课时"
                                                   for _, p in xs[:6]) + ("…" if len(xs) > 6 else ""))
    over = [p for p in pkgs if p["over"] > 1e-9]
    unmatched = [d for d in t["recs"] if d.get("pkg") is None]
    if over or unmatched:
        print(f"\n⚠ 有 {len(over)} 个课包消耗超过总课时、{len(unmatched)} 条上课记录对不上课包，先跑 check 看明细")
    print(f"\n已生成：\n  {out}")
    print("    4 张表：学员课包明细、月度课消收入、预警清单、按老师课时")
    return 0


RULE_NAME = {"actual": "按实际单价退剩余购买课时（退费 = 剩余购买课时 × 实际单价）",
             "list": "已上课时按原价扣回（退费 = 实付 − 已上课时 × 原价）",
             "fee": "剩余金额扣手续费（退费 = 剩余购买课时 × 实际单价 × (1 − 手续费比例)）"}


def cmd_refund(a):
    t, today, pkgs = _prepare(a)
    _head(t, today)
    fee = parse_ratio(a.fee) if a.rule == "fee" else 0.0
    if a.rule == "list" and a.list_price is not None and a.list_price <= 0:
        raise hk.UserError("--list-price 原价要是正数")
    rule_name = RULE_NAME[a.rule] + (f"，手续费 {fee * 100:g}%" if a.rule == "fee" else "") + \
        (f"，原价 {money(a.list_price)}/课时" if a.rule == "list" and a.list_price is not None else "")
    sel = [p for p in pkgs if p["student"] and not (p["status"] and ("退费" in p["status"]))]
    if a.student:
        sel = [p for p in sel if key(p["student"]) == key(a.student)]
        if not sel:
            names = sorted({p["student"] for p in pkgs if p["student"]})
            raise hk.UserError(f"课包表里没有「{a.student}」（或者已经退过费）；有这些学员：{'、'.join(names[:30])}")
    else:
        sel = [p for p in sel if p["rem_paid"] > 1e-9 and not p["closed"]]
    if not sel:
        raise hk.UserError("没有剩余购买课时的课包，没什么可退的")
    people = {}
    for p in sel:
        amt, steps = refund_calc(p, a.rule, a.list_price, fee)
        people.setdefault(p["student"], []).append((p, amt, steps))
    people = list(people.items())
    out = hk.new_path(Path(a.out_dir or ".") / "退费测算单.xlsx")
    refund_xlsx(out, people, rule_name, today)
    print(f"\n规则：{rule_name}")
    rows = [[n, p["course"], fh(p["rem_paid"]), fh(p["rem_gift"]), money(p["rem_amt"]), money(amt)]
            for n, items in people for p, amt, _ in items]
    print_table(["学员", "课程", "剩余购买", "剩余赠送", "剩余金额", "退费"], rows[:40])
    if len(rows) > 40:
        print(f"  …… 共 {len(rows)} 行，全部在 Excel 里")
    total = sum(amt for _, items in people for _, amt, _ in items)
    print(f"\n{len(people)} 人，退费测算合计 {money(total)}")
    if len(people) <= 3:
        for n, items in people:
            for p, amt, steps in items:
                print(f"\n【{n}/{p['course']}】")
                for x in steps:
                    print("  " + x)
    print(f"\n已生成：\n  {out}（汇总 + 每人一张，可直接打印签字）")
    return 0


def cmd_check(a):
    a.gift_first = False
    a.leave_deduct = False
    t, today, pkgs = _prepare(a)
    _head(t, today)
    for r in ("student", "course", "buy_h", "paid"):
        if r not in t["pcols"]:
            print(f"  ✘ 课包表缺列：{PKG_NAME[r]}")
    for r in ("student", "course", "date", "hours"):
        if r not in t["rcols"]:
            print(f"  ✘ 上课记录缺列：{REC_NAME[r]}")
    if "sign" not in t["rcols"]:
        print("  ⚠ 上课记录没有「签到」列：每一条都按已签到扣课时")
    prob = validate(t, today)
    print()
    for lv, head in (("✘", "必须改：不改的话剩余课时、课消收入和退费都会算错"),
                     ("⚠", "留意"), ("·", "看情况")):
        xs = [p for p in prob if p[0] == lv]
        print(f"{lv} {head}（{len(xs)}）")
        for i, (_, w, what, fix) in enumerate(xs, 1):
            print(f"  {i}. {w}　{what}")
            print(f"     怎么改：{fix}")
        print()
    nb = sum(1 for p in prob if p[0] == "✘")
    print(f"合计：✘ {nb} 条，⚠ {sum(1 for p in prob if p[0] == '⚠')} 条，· {sum(1 for p in prob if p[0] == '·')} 条")
    print("先把 ✘ 改掉再跑 ledger / refund。" if nb else "✘ 没有；可以跑 ledger 出台账、refund 测算退费。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    st = _styles()
    today = base_date(a)

    def d(n):
        return today + timedelta(days=int(n))

    # 学员, 电话, 课程, 购买日, 购买课时, 赠送课时, 实付, 有效期至, 状态
    pk = [
        ("王一诺", "13800001111", "少儿英语", d(-150), 40, 4, 6000, d(215), "在读"),
        ("李思远", "13800002222", "少儿英语", d(-140), 48, 0, 6720, d(225), "在读"),
        ("陈可欣", "13800003333", "钢琴", d(-200), 24, 2, 4800, d(20), "在读"),
        ("刘子墨", "", "钢琴", d(-380), 20, 0, 3600, d(-15), "在读"),
        ("赵晨曦", "13800005555", "美术", d(-120), 30, 3, 3600, d(245), "在读"),
        ("孙浩然", "13800006666", "编程", d(-100), 36, 6, 7200, d(265), "在读"),
        ("周雨桐", "13800007777", "美术", d(-90), 30, 0, 3300, d(275), "冻结"),
        ("吴俊杰", "13800008888", "编程", d(-160), 10, 0, 2000, d(25), "在读"),
        ("郑安琪", "13800009999", "少儿英语", d(-60), 20, 2, 0, d(305), "在读"),
        ("黄一鸣", "13900001234", "钢琴", d(-50), 24, 0, 5040, d(-80), "在读"),
        ("王一诺", "13800001111", "美术", d(-40), 20, 0, 2400, d(325), "在读"),
        ("马晓彤", "13900005678", "编程", d(-300), 30, 0, 5400, d(-60), "已退费"),
    ]
    T = {"少儿英语": "林老师", "钢琴": "许老师", "美术": "唐老师", "编程": "高老师"}
    rec = []

    def classes(name, course, start, n, step=7, h=1, signs=None):
        for i in range(n):
            s = signs[i] if signs and i < len(signs) else "是"
            rec.append((name, course, d(start + i * step), h, T[course], s))

    classes("王一诺", "少儿英语", -145, 17, step=8,
            signs=["是"] * 5 + ["请假"] + ["是"] * 6 + ["请假"] + ["是"] * 4)  # 15 节签到、2 次请假
    classes("李思远", "少儿英语", -135, 18, step=7, h=1)
    classes("陈可欣", "钢琴", -195, 18, step=10, h=1)
    classes("刘子墨", "钢琴", -370, 12, step=14, h=1)
    classes("赵晨曦", "美术", -115, 14, step=7, h=1.5)
    classes("孙浩然", "编程", -95, 12, step=7, h=2)
    classes("周雨桐", "美术", -88, 4, step=7, h=1.5)
    classes("吴俊杰", "编程", -155, 12, step=12, h=1, signs=["是"] * 10 + ["否", "是"])
    classes("郑安琪", "少儿英语", -55, 8, step=7, h=1)
    classes("王一诺", "美术", -38, 5, step=7, h=1.5)
    # 故意留的问题
    rec.append(("李思源", "少儿英语", d(-20), 1, "林老师", "是"))          # 1. 名字写错，课包里找不到
    rec.append(("吴俊杰", "编程", d(-6), 1, "高老师", "是"))                # 2. 吴俊杰买 10 课时，前面已签到 11，再加 2 共超 3
    rec.append(("吴俊杰", "编程", d(-5), 1, "高老师", "是"))
    rec.append(("孙浩然", "编程", d(-110), 2, "高老师", "是"))              # 3. 上课早于购买日
    rec.append(("赵晨曦", "美术", d(-115), 1.5, "唐老师", "是"))           # 6. 同一天同课程重复签到
    # 4. 郑安琪实付 0；5. 黄一鸣有效期早于购买日（见课包表）
    rec.sort(key=lambda x: (x[2], x[0]))

    wb = Workbook()
    ws = wb.active
    ws.title = "课包"
    head = ["学员", "电话", "课程", "购买日", "购买课时", "赠送课时", "实付金额", "有效期至", "状态"]
    for j, h in enumerate(head, 1):
        c = ws.cell(1, j, h)
        c.font, c.fill = st["bold"], st["head"]
    for i, r in enumerate(pk, 2):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if isinstance(v, date):
                c.number_format = "yyyy-mm-dd"
    for col, w in zip("ABCDEFGHI", (10, 14, 10, 12, 9, 9, 10, 12, 8)):
        ws.column_dimensions[col].width = w
    ws2 = wb.create_sheet("上课记录")
    head = ["学员", "课程", "上课日期", "课时数", "老师", "签到"]
    for j, h in enumerate(head, 1):
        c = ws2.cell(1, j, h)
        c.font, c.fill = st["bold"], st["head"]
    for i, r in enumerate(rec, 2):
        for j, v in enumerate(r, 1):
            c = ws2.cell(i, j, v)
            if isinstance(v, date):
                c.number_format = "yyyy-mm-dd"
    for col, w in zip("ABCDEF", (10, 10, 12, 8, 10, 8)):
        ws2.column_dimensions[col].width = w
    target = Path(a.out or ".")
    if target.suffix.lower() != ".xlsx":
        target = target / "课消.xlsx"
    out = hk.new_path(target)
    wb.save(str(out))
    print(f"已生成示例：{out}")
    print(f"  课包 {len(pk)} 个（12 名学员次、4 门课），上课记录 {len(rec)} 条，基准日 {today.isoformat()}")
    print("  手算核对：王一诺 少儿英语 买 40 课时实付 6000 送 4 课时，签到 15 节（另有 2 次请假不扣）"
          "→ 单价 150，剩余购买 25、赠送 4；actual 退 3750，list（原价 200）退 3000，fee（10%）退 3375")
    print("  故意留的 6 处问题：上课记录里「李思源」课包找不到；吴俊杰 编程 消耗超过总课时；"
          "孙浩然有一节课早于购买日；郑安琪实付 0；黄一鸣有效期早于购买日；赵晨曦同一天同课程重复签到。")
    print("  另外：刘子墨到期未消、陈可欣即将到期、周雨桐长期未上课，用来看预警清单。")
    print(f"\n接着跑：check {out.name}　ledger {out.name}　refund {out.name} --rule actual")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读课包和上课记录、能写台账和测算单")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        mod = Path(getattr(hk, "__file__", ""))
        print(f"公共库 hk_route 能 import：{mod.name}（{mod.parent.name}/）")
        for fn in ("UserError", "new_path", "need_file", "run"):
            if not hasattr(hk, fn):
                ok = False
                print(f"公共库缺 {fn}，换一份新的 _common 再试")
    except Exception as e:  # noqa: BLE001
        ok = False
        print(f"公共库有问题：{e}")
    print("CSV 用标准库读，Excel 用 openpyxl；本技能不需要 Word。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="cc4.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    def common(c):
        c.add_argument("file", help="课包表（xlsx/csv）；上课记录可以是同一个 Excel 里的另一张表")
        c.add_argument("--records", help="上课记录在另一个文件里时指定")
        c.add_argument("--today", help="按哪天算（默认今天）")
        c.add_argument("--gift-first", action="store_true", help="先消赠送课时（默认先消购买课时）")
        c.add_argument("--leave-deduct", action="store_true", help="请假也扣课时（默认不扣）")

    c = s.add_parser("ledger", help="出课消台账 Excel：课包明细、月度课消收入、预警清单、按老师课时")
    common(c)
    c.add_argument("--idle", type=int, default=IDLE_DAYS, help="多少天没上课算长期未上课，默认 30")
    c.add_argument("--soon", type=int, default=SOON_DAYS, help="多少天内到期算即将到期，默认 30")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("refund", help="退费测算：--rule actual / list / fee，出退费测算单 Excel")
    common(c)
    c.add_argument("--rule", choices=("actual", "list", "fee"), default="actual",
                   help="actual 按实际单价；list 已上课时按原价扣回；fee 剩余金额扣手续费")
    c.add_argument("--list-price", type=float, help="list 规则的原价（元/课时）；不给就用课包表的「原价」列")
    c.add_argument("--fee", default="0", help="fee 规则的手续费比例：10%%、10 或 0.1")
    c.add_argument("--student", help="只算这个学员")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("check", help="查数据：对不上课包、超总课时、上课早于购买、实付≤0、有效期倒挂、重复签到")
    c.add_argument("file")
    c.add_argument("--records")
    c.add_argument("--today")
    c = s.add_parser("sample", help="造示例：课消.xlsx（课包 + 上课记录），故意留 6 处问题")
    c.add_argument("--out", help="存到哪个文件或目录")
    c.add_argument("--today", help="按哪天算（默认今天）")
    return hk.run(p, {"ledger": cmd_ledger, "refund": cmd_refund, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
