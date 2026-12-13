"""员工台账·合同到期·试用期·年假：读员工信息表（工号、姓名、部门、岗位、入职日期、合同起止、
试用期起止、月薪、社保基数、年假天数、已休年假、续签次数、状态），算工龄、合同到期倒计时
（30/60/90 天）、试用期到期与法定上限、年假应休/已休/余额和未休折算、社保基数与月薪偏差、
入职满一个月未签合同的用工风险；出员工台账 Excel、到期提醒日历和风险清单 Word。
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

DISCLAIM = ("台账是管理参考：年限、试用期、年假和补偿按《劳动合同法》《职工带薪年休假条例》的"
            "一般规定算，具体以劳动合同、员工手册和当地规定为准；涉及解除、补偿、争议的，"
            "先问劳动法律师或当地人社部门。")

DEFAULT_DAYS = 30      # 合同到期前多少天提醒（--days）
PROB_REMIND = 7        # 试用期提前几天提醒
PAY_DAYS = 21.75       # 月计薪天数，算日工资用
ONBOARD_LIMIT = 30     # 入职满多少天必须签书面合同

ALIASES = {
    "no": ("工号", "员工编号", "员工号", "职工号", "工号编码", "人员编号"),
    "name": ("姓名", "员工姓名", "名字", "员工"),
    "dept": ("部门", "所属部门", "部门名称", "一级部门", "所在部门"),
    "job": ("岗位", "职位", "职务", "岗位名称", "职位名称"),
    "hire": ("入职日期", "入职时间", "入职日", "到岗日期", "报到日期", "入职"),
    "work_start": ("参加工作日期", "参加工作时间", "首次参加工作日期", "累计工龄起算日", "工龄起算日"),
    "start": ("合同起始日", "合同起始日期", "合同开始日", "合同开始日期", "合同起始", "合同开始",
              "本合同起始日"),
    "end": ("合同到期日", "合同到期日期", "合同终止日", "合同终止日期", "合同结束日", "合同截止日",
            "合同到期", "合同截止", "到期日"),
    "ps": ("试用期起始日", "试用期开始日", "试用期起", "试用期开始", "试用期起始", "试用期开始日期"),
    "pe": ("试用期到期日", "试用期结束日", "试用期止", "试用期结束", "试用期到期", "试用期结束日期"),
    "salary": ("月薪", "月工资", "工资", "基本工资", "月收入", "月度工资", "月薪标准"),
    "base": ("社保基数", "社保缴费基数", "缴费基数", "参保基数", "社保工资", "申报基数"),
    "days": ("年假天数", "年假", "应休年假", "法定年假", "带薪年假", "年假标准"),
    "used": ("已休年假", "已休", "已休天数", "已使用年假", "已休年假天数", "年假已休"),
    "renew": ("续签次数", "已续签次数", "续签", "合同次数", "已续签"),
    "status": ("状态", "在职状态", "员工状态", "人员状态", "用工状态"),
}

ROLE_ORDER = ["no", "name", "dept", "job", "hire", "work_start", "start", "end",
              "ps", "pe", "salary", "base", "days", "used", "renew", "status"]

ROLE_NAME = {
    "no": "工号", "name": "姓名", "dept": "部门", "job": "岗位", "hire": "入职日期",
    "work_start": "参加工作日期", "start": "合同起始日", "end": "合同到期日",
    "ps": "试用期起始日", "pe": "试用期到期日", "salary": "月薪", "base": "社保基数",
    "days": "年假天数", "used": "已休年假", "renew": "续签次数", "status": "状态",
}

EXCLUDE = ("合计", "小计", "总计", "备注", "说明", "序号")

ACTIVE = ("在职", "试用期", "实习", "试用", "在岗", "正式", "正式员工")
PENDING = ("待入职", "待报到")
GONE = ("离职", "已离职", "退休", "辞退", "解聘", "停薪留职", "已退休")

LEVEL_ORDER = {"高": 0, "中": 1, "低": 2}
KIND_ORDER = ["合同", "试用期", "年假", "社保", "用工"]

DATE_FIELDS = {"hire": "入职日期", "start": "合同起始日", "end": "合同到期日",
               "ps": "试用期起始日", "pe": "试用期到期日", "work_start": "参加工作日期"}
NUM_FIELDS = {"salary": "月薪", "base": "社保基数", "days": "年假天数",
              "used": "已休年假", "renew": "续签次数"}


# ---------- 表头 ----------

def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s\u00a0]+", "", s)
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
    """先精确匹配，再按最长别名匹配，避免「已休年假」被「年假」抢走"""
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
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r)
        score = len(cols) + (3 if "name" in cols else 0) + (2 if "hire" in cols else 0)
        if score > best[0]:
            best = (score, i, cols)
    return best[1], best[2]


def read_rows(f, sheet=None):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet；Excel 才需要指定表名")
        text = hk.read_text(f)
        head = text[:4000]
        delim = "\t" if head.count("\t") > head.count(",") else ","
        import csv
        import io
        return [list(r) for r in csv.reader(io.StringIO(text), delimiter=delim)], "CSV"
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
        best = None
        for name in names:
            rows = [list(r) for r in wb[name].iter_rows(values_only=True)]
            if not rows:
                continue
            if len(rows) > 20000:
                rows = rows[:20000]
            _, cols = find_header(rows)
            score = len(cols) + (3 if "name" in cols else 0) + (2 if "hire" in cols else 0)
            if best is None or score > best[0]:
                best = (score, name, rows)
        if best is None:
            raise hk.UserError("这个 Excel 是空的")
        return best[2], best[1]
    finally:
        wb.close()


# ---------- 日期和数字 ----------

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)

EXCEL_EPOCH = date(1899, 12, 30)


def parse_date(v):
    """认日期：datetime、Excel 日期序列号、2026-01-10、2026/1/10、2026年1月10日、20260110"""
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
    s = str(v).strip().replace("　", " ")
    if not s:
        return None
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
    s = str(v).strip().replace(",", "").replace("，", "").replace("￥", "").replace("¥", "")
    s = s.replace("（", "(").replace("）", ")").replace(" ", "").replace("　", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--", "待定"):
        return None
    s = s.replace("元", "").replace("整", "")
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)\s*(万|千)?", s)
    if not m:
        return None
    x = float(m.group(1))
    x *= {"万": 1e4, "千": 1e3}.get(m.group(2) or "", 1)
    return -x if neg else x


def add_months(d, n):
    """加减整月：跨月末按当月天数收口（1 月 31 日 + 1 个月 = 2 月 28 日）"""
    y, m = divmod(d.month - 1 + n, 12)
    y += d.year
    m += 1
    for day in (d.day, 30, 29, 28):
        try:
            return date(y, m, day)
        except ValueError:
            continue
    return date(y, m, 1)


def months_between(a, b):
    """a 到 b 的整月数，不足一个月舍去；b 早于 a 返回负数"""
    if a is None or b is None:
        return None
    sign = 1
    if b < a:
        a, b, sign = b, a, -1
    n = (b.year - a.year) * 12 + (b.month - a.month)
    if add_months(a, n) > b:
        n -= 1
    return sign * n


def fmt_tenure(m):
    if m is None:
        return "—"
    m = max(m, 0)
    y, mo = divmod(m, 12)
    if y and mo:
        return f"{y} 年 {mo} 个月"
    if y:
        return f"{y} 年"
    return f"{mo} 个月"


def fmt_d(d):
    return "" if d is None else d.isoformat()


def money(x):
    return "—" if x is None else f"{x:,.0f}"


# ---------- 规则 ----------

def status_kind(st):
    s = str(st or "").strip()
    if not s or s in ACTIVE:
        return "active"
    if s in PENDING:
        return "pending"
    if s in GONE:
        return "gone"
    return "active"          # 认不出的状态按在职算，但 check 会拦下来，别让人凭空消失


def contract_tier(left):
    if left is None:
        return "没填到期日"
    if left < 0:
        return "已过期"
    if left <= 30:
        return "30 天内"
    if left <= 60:
        return "60 天内"
    if left <= 90:
        return "90 天内"
    return "90 天以上"


def prob_limit(start, end):
    """试用期法定上限（月）：3 个月以下不得约定；3 个月–1 年 ≤1；1–3 年 ≤2；3 年以上/无固定 ≤6"""
    if not start:
        return None
    if not end:
        return 6
    length = months_between(start, end) or 0
    if length < 3:
        return 0
    if length < 12:
        return 1
    if length < 36:
        return 2
    return 6


def statutory_days(hire, work_start, today):
    """法定年假：累计工龄 <1 年按当年剩余日历天数折算；1–10 年 5 天；10–20 年 10 天；≥20 年 15 天"""
    anchor = work_start or hire
    if not anchor:
        return None
    m = months_between(anchor, today)
    if m is None:
        return None
    if m < 12:
        if not hire:
            return 0
        y0, y1 = date(today.year, 1, 1), date(today.year, 12, 31)
        start = max(hire, y0)
        rest = (y1 - start).days + 1
        return int(5 * rest / 365)
    if m < 120:
        return 5
    if m < 240:
        return 10
    return 15


def prob_verdict(d):
    if not d["ps"] and not d["pe"]:
        return "没填试用期"
    if not d["ps"] or not d["pe"]:
        return "试用期只填了一头"
    if d["pe"] < d["ps"]:
        return "试用期日期倒挂"
    if d["end"] and d["pe"] > d["end"]:
        return "试用期超出合同期"
    lim = d["prob_limit"]
    if lim == 0:
        return "3 个月以下合同不得约定试用期"
    if lim is not None and d["prob_len"] is not None and d["prob_len"] > lim:
        return f"超法定上限（{lim} 个月）"
    left = d["prob_left"]
    if left is None:
        return "—"
    if left < 0:
        return "试用期已结束"
    if left <= PROB_REMIND:
        return f"{PROB_REMIND} 天内到期"
    return "试用期内"


# ---------- 解析 ----------

def parse_rows(rows, hrow, cols, units):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        name = str(g("name") or "").strip()
        if name in ("合计", "小计", "总计") or name.startswith("合计"):
            continue
        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        rec = {"row": i + 1, "name": name, "bad": [], "raw": {}}
        for role, label in DATE_FIELDS.items():
            v = g(role)
            rec["raw"][role] = v
            rec[role] = parse_date(v)
            if str(v if v is not None else "").strip() and rec[role] is None:
                rec["bad"].append((role, "date", str(v).strip()))
        for role, label in NUM_FIELDS.items():
            v = g(role)
            rec["raw"][role] = v
            rec[role] = to_num(v)
            if str(v if v is not None else "").strip() and rec[role] is None:
                rec["bad"].append((role, "num", str(v).strip()))
        for role in ("no", "dept", "job", "status"):
            rec[role] = str(g(role) or "").strip()
        if rec["salary"] is not None and units.get("salary", 1) != 1:
            rec["salary"] *= units["salary"]
        if rec["base"] is not None and units.get("base", 1) != 1:
            rec["base"] *= units["base"]
        out.append(rec)
    return out


# ---------- 算数 ----------

def enrich(rec, today):
    d = dict(rec)
    hire = rec["hire"]
    d["tenure_m"] = months_between(hire, today) if hire else None
    d["tenure"] = fmt_tenure(d["tenure_m"])
    d["status_kind"] = status_kind(rec["status"])

    end = rec["end"]
    d["left"] = (end - today).days if end else None
    d["tier"] = contract_tier(d["left"])
    d["contract_len"] = months_between(rec["start"], end) if rec["start"] and end else None

    ps, pe = rec["ps"], rec["pe"]
    d["prob_left"] = (pe - today).days if pe else None
    d["prob_len"] = months_between(ps, pe) if ps and pe else None
    d["prob_limit"] = prob_limit(rec["start"] if rec["start"] else ps, end)
    d["prob_verdict"] = prob_verdict(d)

    legal = statutory_days(hire, rec["work_start"], today)
    d["ent_legal"] = legal
    ent = max([x for x in (legal, rec["days"]) if x is not None], default=None)
    d["ent"] = ent
    d["used"] = rec["used"] if rec["used"] is not None else 0.0
    d["balance"] = (ent - d["used"]) if ent is not None else None
    d["daily"] = (rec["salary"] / PAY_DAYS) if rec["salary"] is not None else None
    d["unused_money"] = (max(d["balance"], 0) * d["daily"] * 2) if d["balance"] and d["daily"] else 0.0

    if rec["base"] is not None and rec["salary"]:
        d["base_dev"] = (rec["base"] - rec["salary"]) / rec["salary"]
    else:
        d["base_dev"] = None

    d["open_ended"] = rec["renew"] is not None and rec["renew"] >= 2
    # 用工风险：入职满一个月还没有任何合同记录（起始日和到期日都空着），
    # 或者第一次签就晚于入职 30 天。有到期日的说明合同已经签了，不报。
    first_late = rec["start"] is not None and (rec["start"] - hire).days > ONBOARD_LIMIT if hire else False
    d["unsigned"] = bool(
        hire and d["status_kind"] == "active" and (today - hire).days >= ONBOARD_LIMIT
        and ((rec["start"] is None and rec["end"] is None)
             or (first_late and rec["renew"] is not None and rec["renew"] <= 0))
    )

    flags = []
    if d["left"] is not None and d["left"] < 0:
        flags.append("合同已过期")
    if d["prob_verdict"].startswith(("超", "试用期超出", "3 个月以下")):
        flags.append("试用期超限")
    if d["balance"] is not None and d["balance"] < 0:
        flags.append("年假超休")
    if d["base_dev"] is not None and abs(d["base_dev"]) > 0.10:
        flags.append("社保待核")
    if d["unsigned"]:
        flags.append("用工风险")
    if d["open_ended"] and d["left"] is not None and d["left"] <= 90:
        flags.append("可签无固定期限")
    d["flags"] = flags
    return d


def validate(items, cols, today):
    prob = []

    def add(lv, d, what, fix):
        prob.append((lv, d["name"] or "（没写姓名）", d["row"], what, fix))

    def bad_role(d, role):
        return any(b[0] == role for b in d["bad"])

    seen = {}
    for d in items:
        if d["no"]:
            seen.setdefault(d["no"], []).append(d)

    for d in items:
        for role, kind, raw in d["bad"]:
            label = ROLE_NAME.get(role, role)
            if kind == "date":
                add("✘", d, f"「{label}」认不出日期：{raw}",
                    f"改成 2026-03-15 这样（或 Excel 日期格式、2026年3月15日、20260315）；"
                    f"确定没有这一项的，把这一格清空，别写「无」「待定」")
            else:
                add("✘", d, f"「{label}」不是数字：{raw}",
                    "只填数字，不要写「元」「/月」；没有的留空")
        if not d["name"]:
            add("✘", d, "姓名空着", "每一行都要有姓名；没有姓名的行会被当成空行跳过")
        if not d["no"]:
            add("⚠", d, "工号空着", "补上工号：台账、提醒和风险清单都按工号认人，重名的尤其要填")
        elif len(seen.get(d["no"], [])) > 1:
            rows = "、".join(str(x["row"]) for x in seen[d["no"]])
            add("✘", d, f"工号「{d['no']}」重复（第 {rows} 行）",
                "一人一个工号：把其中一个改成新工号；确实是同一个人的，合并成一行再跑")
        if not d["bad"] and d["status"] and d["status"] not in ACTIVE + PENDING + GONE:
            add("✘", d, f"状态写的是「{d['status']}」，认不出",
                "状态只能写：在职、试用期、实习、待入职、离职、已离职、退休、辞退、停薪留职")
        if not d["status"]:
            add("⚠", d, "状态空着，按在职算", "补上状态；离职的写成「离职」，不然到期提醒还会一直提醒")
        if not d["hire"]:
            if not bad_role(d, "hire"):
                add("✘", d, "缺入职日期", "补上入职日期：工龄、年假天数、用工风险都靠它算")
        elif d["hire"] > today and d["status_kind"] != "pending":
            add("✘", d, f"入职日期 {fmt_d(d['hire'])} 在今天之后",
                "确认是不是写错了年份；确实是待入职的，状态写成「待入职」")
        if d["start"] and d["end"] and d["end"] < d["start"]:
            add("✘", d, f"合同到期日 {fmt_d(d['end'])} 早于起始日 {fmt_d(d['start'])}",
                "日期倒挂了：多半是年份写错；改对之后重新跑，倒计时才准")
        if d["ps"] and d["pe"] and d["pe"] < d["ps"]:
            add("✘", d, f"试用期到期日 {fmt_d(d['pe'])} 早于起始日 {fmt_d(d['ps'])}",
                "把试用期起止改成正确日期；试用期一般是入职当天起算")
        if d["pe"] and d["end"] and d["pe"] > d["end"]:
            add("✘", d, f"试用期到期日 {fmt_d(d['pe'])} 晚于合同到期日 {fmt_d(d['end'])}",
                "试用期必须在合同期内：要么改合同到期日，要么缩短试用期")
        if d["ps"] and d["start"] and d["ps"] < d["start"]:
            add("⚠", d, f"试用期起始日 {fmt_d(d['ps'])} 早于合同起始日 {fmt_d(d['start'])}",
                "确认合同起始日：试用期从用工之日起算，不该早于合同")
        if d["prob_verdict"].startswith("超法定上限"):
            add("⚠", d, f"试用期 {d['prob_len']} 个月，超法定上限（{d['prob_limit']} 个月）"
                f"：合同 {d['contract_len']} 个月",
                "把试用期改到上限内（3 个月–1 年 ≤1 个月，1–3 年 ≤2 个月，3 年以上或无固定期限 ≤6 个月）；"
                "已经超期履行的，超出部分按已履行试用期月薪赔偿，先和员工协商")
        if d["prob_verdict"] == "3 个月以下合同不得约定试用期":
            add("⚠", d, "合同不到 3 个月，却约定了试用期", "3 个月以下的合同不得约定试用期，删掉试用期日期")
        if d["prob_verdict"] == "试用期只填了一头":
            add("⚠", d, "试用期只填了起始日或到期日", "两头都填，或者都不填")
        if not d["end"] and d["status_kind"] == "active" and not d["bad"]:
            add("⚠", d, "没填合同到期日", "无固定期限的，在备注里注明；有期限的必须补上，否则没有到期提醒")
        if d["unsigned"]:
            if d["start"] is None:
                what = (f"入职 {fmt_d(d['hire'])}，到今天是 {(today - d['hire']).days} 天，"
                        "合同起始日和到期日都空着")
            else:
                what = (f"入职 {fmt_d(d['hire'])}，合同起始日却是 {fmt_d(d['start'])}，"
                        f"晚了 {(d['start'] - d['hire']).days} 天")
            add("⚠", d, "用工风险：" + what,
                "用工之日起一个月内要签书面合同：马上补签，起始日写实际用工日；"
                "满一个月未签的，从第二个月起有二倍工资风险")
        if d["balance"] is not None and d["balance"] < 0:
            add("✘", d, f"已休年假 {d['used']:g} 天，超过应休 {d['ent']:g} 天",
                "先核对考勤和请假单：多休的按事假或协商扣回；已离职的按未休负数处理，别直接算成补偿")
        if d["ent_legal"] is not None and d["days"] is not None and d["days"] < d["ent_legal"]:
            add("⚠", d, f"年假天数 {d['days']:g} 天，低于法定 {d['ent_legal']:g} 天",
                "法定年假是底线：把年假天数补到法定标准；公司额外的福利年假另算")
        if (d["salary"] is None and not bad_role(d, "salary")) or (d["salary"] is not None
                                                                  and d["salary"] <= 0):
            add("⚠", d, "月薪没填或不是正数", "补上月薪：未休年假折算金额要用它算日工资")
        if d["base"] is None and not bad_role(d, "base"):
            add("⚠", d, "社保基数没填", "补上社保缴费基数，才能核对是不是按实际工资申报")
        if d["base_dev"] is not None and abs(d["base_dev"]) > 0.10:
            way = "低于" if d["base_dev"] < 0 else "高于"
            add("⚠", d, f"社保基数 {money(d['base'])} 比月薪 {money(d['salary'])} {way} "
                f"{abs(d['base_dev']) * 100:.1f}%（待核）",
                "核对上年度月平均工资和当地基数上下限：按下限申报的要有依据，低于实际工资的会被要求补缴")
        if d["open_ended"] and d["left"] is not None and d["left"] <= 90:
            add("·", d, f"已续签 {d['renew']:g} 次，本次到期是第 {d['renew'] + 1:g} 次签订",
                "员工提出或同意续订的，应当订立无固定期限合同；到期前把意向谈清楚")
        if d["status_kind"] == "gone" and d["end"] and d["end"] > today:
            add("·", d, f"状态是「{d['status']}」，合同到期日却在将来（{fmt_d(d['end'])}）",
                "确认离职手续办完没有、合同是否已终止；办完的把状态和合同到期日一起改掉")
    order = {"✘": 0, "⚠": 1, "·": 2}
    prob.sort(key=lambda p: (order[p[0]], p[2]))
    return prob


# ---------- 风险 ----------

def build_risks(items, today, days):
    out = []

    def add(lv, kind, d, what, basis, how):
        out.append({"lv": lv, "kind": kind, "rec": d, "what": what, "basis": basis, "how": how})

    contract_basis = ("《劳动合同法》第十条：建立劳动关系应当订立书面劳动合同；第十四条：连续订立二次"
                      "固定期限劳动合同后，劳动者提出或者同意续订的，应当订立无固定期限劳动合同；"
                      "第八十二条：自用工之日起超过一个月不满一年未订立书面劳动合同的，应当支付二倍工资")
    for d in items:
        if d["status_kind"] != "active":
            continue
        # 合同
        if d["end"] is None:
            add("低", "合同", d, "表里没有合同到期日，合同到期倒计时和提醒都排不出来",
                "无固定期限合同没有到期日；有固定期限合同的到期日必须写清楚",
                "确认是无固定期限还是漏填：无固定期限的注明；有期限的补上到期日")
        elif d["left"] is not None and d["left"] < 0:
            add("高", "合同", d,
                f"合同已于 {fmt_d(d['end'])} 到期，已过期 {-d['left']} 天，状态还是「{d['status'] or '空'}」",
                contract_basis,
                "先定：继续用人的立即补签书面合同（起始日写实际用工日）；不再用的按第四十四条出具终止通知、"
                "结清工资和补偿；超过一个月没签的，二倍工资风险已经产生，别再拖")
        elif d["left"] is not None and d["left"] <= days:
            add("中", "合同", d,
                f"合同 {fmt_d(d['end'])} 到期，还剩 {d['left']} 天",
                "《劳动合同法》第四十四条：劳动合同期满即终止；第四十六条：除用人单位维持或提高条件"
                "续订而劳动者不同意外，期满终止要支付经济补偿",
                "本周定续签还是不续：续签的在到期前签好；不续的提前书面通知，算清经济补偿（每满一年一个月工资）")
        elif d["left"] is not None and d["left"] <= 90:
            add("低", "合同", d,
                f"合同 {fmt_d(d['end'])} 到期，还剩 {d['left']} 天",
                "《劳动合同法》第四十四条、第四十六条",
                "排进下季度的续签计划，到期前 30 天再确认一次")
        if d["open_ended"] and d["left"] is not None and d["left"] <= 90:
            add("中" if d["left"] <= days else "低", "合同", d,
                f"已连续订立 {d['renew'] + 1:g} 次固定期限合同，本次到期续签时应签无固定期限",
                "《劳动合同法》第十四条第二款第三项：连续订立二次固定期限劳动合同，且劳动者没有"
                "第三十九条和第四十条第一项、第二项规定的情形，续订劳动合同时，除劳动者提出订立"
                "固定期限劳动合同外，应当订立无固定期限劳动合同",
                "到期前书面确认员工意愿：员工要求无固定期限的，按无固定期限签；别再签第三次固定期限")

        # 试用期
        if d["pe"] and d["end"] and d["pe"] > d["end"]:
            add("高", "试用期", d,
                f"试用期到期日 {fmt_d(d['pe'])} 晚于合同到期日 {fmt_d(d['end'])}",
                "《劳动合同法》第十九条：试用期包含在劳动合同期限内",
                "改数据：试用期必须在合同期内；合同延长了才能延长试用期，且总长不能超上限")
        elif d["prob_verdict"].startswith("超法定上限"):
            add("高", "试用期", d,
                f"试用期 {d['prob_len']} 个月，法定上限 {d['prob_limit']} 个月（合同 {d['contract_len']} 个月）",
                "《劳动合同法》第十九条：合同三个月以上不满一年的试用期不得超过一个月；一年以上不满三年的"
                "不得超过二个月；三年以上固定期限和无固定期限的不得超过六个月。第八十三条：违法约定试用期，"
                "已履行的按试用期满月工资为标准，按已履行的超过法定试用期的期间向劳动者支付赔偿金",
                "立即改：把试用期缩到上限内并书面确认转正日期；已经超期履行的，按超出的月数×转正月薪准备赔偿，"
                "先和员工协商，别等到仲裁")
        elif d["prob_left"] is not None and 0 <= d["prob_left"] <= PROB_REMIND:
            add("中", "试用期", d,
                f"试用期 {fmt_d(d['pe'])} 到期，还剩 {d['prob_left']} 天",
                "《劳动合同法》第二十一条：试用期内除劳动者有第三十九条和第四十条第一项、第二项规定的情形外，"
                "用人单位不得解除劳动合同；解除的应当说明理由",
                "这几天内定：转正就发转正通知；不符合录用条件的，在到期前拿出考核记录和不符合录用条件的证据，"
                "书面解除并说明理由，过期再解除就是违法解除")
        elif d["prob_left"] is not None and d["prob_left"] < 0 and d["status"] == "试用期":
            add("中", "试用期", d,
                f"试用期 {fmt_d(d['pe'])} 已经结束 {-d['prob_left']} 天，状态还是「试用期」",
                "《劳动合同法》第十九条：同一用人单位与同一劳动者只能约定一次试用期；试用期届满即转为正式",
                "补发转正通知、改状态；转正工资和社保基数从转正日起算")

        # 年假超休
        if d["balance"] is not None and d["balance"] < 0:
            add("高", "年假", d,
                f"已休年假 {d['used']:g} 天，超过应休 {d['ent']:g} 天，多了 {-d['balance']:g} 天",
                "《职工带薪年休假条例》第三条：累计工作满 1 年不满 10 年的年休假 5 天，满 10 年不满 20 年的 10 天，"
                "满 20 年的 15 天；超出部分不属于法定年假，不能直接算成公司给的福利",
                "核对请假单和考勤：确实多休的，按事假处理或和员工协商在下一年度扣减，留书面确认；"
                "离职人员多休的，可从工资中依法扣减")
        # 社保
        if d["base_dev"] is not None and abs(d["base_dev"]) > 0.10:
            way = "低" if d["base_dev"] < 0 else "高"
            add("中", "社保", d,
                f"社保基数 {money(d['base'])}，比月薪 {money(d['salary'])} {way} {abs(d['base_dev']) * 100:.1f}%（待核）",
                "《社会保险法》第十二条、第六十条：用人单位应当自行申报、按时足额缴纳社会保险费；"
                "缴费基数一般按职工上年度月平均工资申报，并受当地社平工资 60%–300% 的上下限约束",
                "对照上年度工资表和当地基数上下限核对：按下限申报的要有依据；低于实际工资的尽快调整，"
                "被稽核要补缴并可能产生滞纳金")
        # 用工
        if d["unsigned"]:
            if d["start"] is None:
                what = (f"入职 {fmt_d(d['hire'])}，到今天 {(today - d['hire']).days} 天，"
                        "表里没有任何合同记录")
            else:
                what = (f"入职 {fmt_d(d['hire'])}，合同起始日却是 {fmt_d(d['start'])}，"
                        f"晚了 {(d['start'] - d['hire']).days} 天")
            add("高", "用工", d, what,
                "《劳动合同法》第十条：已建立劳动关系未同时订立书面劳动合同的，应当自用工之日起一个月内订立；"
                "第八十二条：自用工之日起超过一个月不满一年未订立书面劳动合同的，应当向劳动者每月支付二倍工资",
                "今天就补签：合同起始日写实际用工日；已经满一个月的，二倍工资从满一个月的次日起算，"
                "越拖越多，先和员工协商补签并留存签字记录")

    # 年假余额：按人列会很吵，合成一条
    act = [d for d in items if d["status_kind"] == "active" and d["balance"] and d["balance"] > 0]
    if act:
        total = sum(d["balance"] for d in act)
        cash = sum(d["unused_money"] for d in act)
        add("中", "年假", act[0] if len(act) == 1 else {"name": f"{len(act)} 人", "no": "", "dept": ""},
            f"年假还有余额：{len(act)} 人合计 {total:g} 天，按日工资 200% 折算约 {money(cash)} 元",
            "《职工带薪年休假条例》第五条：单位根据生产、工作的具体情况，并考虑职工本人意愿，统筹安排年休假；"
            "确因工作需要不能安排年休假的，经职工本人同意，可以不安排，对职工应休未休的年休假天数，"
            "按照该职工日工资收入的 300% 支付年休假工资报酬（其中含正常工作期间的工资）",
            "先排休：按部门做一张到年底的排休表，优先安排余额多、工龄长的；确实排不开的，年末按 200% 额外部分"
            "（合计 300%）折算，并留员工书面同意")

    def key(r):
        d = r["rec"]
        urgent = d.get("left") if isinstance(d.get("left"), int) else 9999
        return (LEVEL_ORDER.get(r["lv"], 9), KIND_ORDER.index(r["kind"]), urgent, d.get("name", ""))

    out.sort(key=key)
    return out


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
        print("  ".join(pad(v, widths[i], right=(i > 0 and re.fullmatch(r"-?[\d,]+(?:\.\d+)?", str(v))))
                       for i, v in enumerate(r)))


# ---------- Excel ----------

def ledger_xlsx(out, items, risks, today, days, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    grey = PatternFill("solid", fgColor="EDEDED")
    wb = Workbook()

    act = [d for d in items if d["status_kind"] == "active"]
    gone = [d for d in items if d["status_kind"] == "gone"]
    depts = {d["dept"] for d in items if d["dept"]}
    tier_n = {t: sum(1 for d in act if d["end"] and d["tier"] == t)
              for t in ("已过期", "30 天内", "60 天内", "90 天内", "90 天以上")}
    ent_sum = sum(d["ent"] or 0 for d in act)
    used_sum = sum(d["used"] or 0 for d in act)
    bal_sum = sum(max(d["balance"] or 0, 0) for d in act)
    cash_sum = sum(d["unused_money"] or 0 for d in act)
    rv = {lv: sum(1 for r in risks if r["lv"] == lv) for lv in ("高", "中", "低")}

    # 一、总览
    ws = wb.active
    ws.title = "总览"
    ws["A1"] = f"员工台账（基准日 {today.isoformat()}）"
    ws["A1"].font = Font(bold=True, size=13)
    lines = [
        f"共 {len(items)} 人：在职 {len(act)}（其中试用期内 "
        f"{sum(1 for d in act if d['prob_left'] is not None and d['prob_left'] >= 0)}）、"
        f"离职/退休 {len(gone)}；部门 {len(depts)} 个",
        f"合同到期：已过期 {tier_n['已过期']}、30 天内 {tier_n['30 天内']}、60 天内 {tier_n['60 天内']}、"
        f"90 天内 {tier_n['90 天内']}、90 天以上 {tier_n['90 天以上']}",
        f"年假：应休合计 {ent_sum:g} 天，已休 {used_sum:g} 天，余额 {bal_sum:g} 天，"
        f"未休折算约 {money(cash_sum)} 元",
        f"风险：高 {rv['高']}、中 {rv['中']}、低 {rv['低']}（明细见「风险」页，说明见风险清单.docx）",
    ]
    if meta:
        lines.append(meta[0])
        lines += list(meta[1:])
    for i, t in enumerate(lines, 2):
        ws.cell(i, 1, t)
    hrow = 2 + len(lines) + 1
    head = ["序号", "工号", "姓名", "部门", "岗位", "状态", "入职日期", "工龄",
            "合同起始", "合同到期", "合同剩余", "到期档位", "续签次数", "无固定期限",
            "试用期起始", "试用期到期", "试用期剩余", "年假应休", "已休", "年假余额",
            "未休折算", "月薪", "社保基数", "基数偏差", "提示"]
    for j, h in enumerate(head, 1):
        c = ws.cell(hrow, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.freeze_panes = ws.cell(hrow + 1, 3)
    widths = [5, 9, 9, 12, 14, 8, 11, 10, 11, 11, 8, 10, 8, 13, 11, 11, 9, 8, 7, 8, 11, 10, 10, 9, 36]
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    for r, d in enumerate(items, hrow + 1):
        vals = [r - hrow, d["no"], d["name"], d["dept"], d["job"], d["status"], d["hire"], d["tenure"],
                d["start"], d["end"], d["left"], d["tier"],
                int(d["renew"]) if d["renew"] is not None else None,
                "可签" if d["open_ended"] else "",
                d["ps"], d["pe"], d["prob_left"],
                d["ent"], d["used"], d["balance"], d["unused_money"],
                d["salary"], d["base"],
                f"{d['base_dev'] * 100:+.1f}%" if d["base_dev"] is not None else "",
                "；".join(d["flags"])]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            if j in (7, 9, 10, 15, 16):
                c.number_format = "yyyy-mm-dd"
            elif j in (21, 22, 23):
                c.number_format = "#,##0"
            elif j in (18, 19, 20):
                c.number_format = "0.0"
            elif j in (11, 17, 13):
                c.number_format = "0"
            if j in (1, 6, 11, 12, 13, 14, 17):
                c.alignment = Alignment(horizontal="center")
        if d["left"] is not None and d["left"] < 0:
            for j in (10, 11, 12):
                ws.cell(r, j).fill = red
        elif d["left"] is not None and d["left"] <= 30:
            for j in (10, 11, 12):
                ws.cell(r, j).fill = yellow
        if d["status_kind"] == "gone":
            for j in range(1, len(head) + 1):
                ws.cell(r, j).fill = grey

    # 二、合同到期
    ws2 = wb.create_sheet("合同到期")
    head = ["工号", "姓名", "部门", "岗位", "合同起始", "合同到期", "合同期限", "剩余天数",
            "档位", "续签次数", "无固定期限", "建议动作"]
    for j, h in enumerate(head, 1):
        c = ws2.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    ws2.freeze_panes = "C2"
    for j, w in enumerate([9, 9, 12, 14, 11, 11, 9, 8, 10, 8, 10, 40], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    rows = sorted([d for d in act if d["end"] and (d["left"] <= 90)], key=lambda x: x["left"])
    for r, d in enumerate(rows, 2):
        if d["left"] < 0:
            act_txt = "立即处理：补签或终止，状态和到期日一起改"
        elif d["left"] <= 30:
            act_txt = "本周定：续签还是不续；不续的提前书面通知"
        elif d["left"] <= 60:
            act_txt = "本月定续签意向，准备合同文本"
        else:
            act_txt = "排进下季度续签计划"
        vals = [d["no"], d["name"], d["dept"], d["job"], d["start"], d["end"],
                f"{d['contract_len']} 个月" if d["contract_len"] is not None else "—",
                d["left"], d["tier"], int(d["renew"]) if d["renew"] is not None else None,
                "可签无固定期限" if d["open_ended"] else "", act_txt]
        for j, v in enumerate(vals, 1):
            c = ws2.cell(r, j, v)
            if j in (5, 6):
                c.number_format = "yyyy-mm-dd"
        if d["left"] < 0:
            for j in (6, 8, 9):
                ws2.cell(r, j).fill = red
        elif d["left"] <= 30:
            for j in (6, 8, 9):
                ws2.cell(r, j).fill = yellow

    # 三、试用期
    ws3 = wb.create_sheet("试用期")
    head = ["工号", "姓名", "部门", "岗位", "合同期限", "试用期起始", "试用期到期", "试用期时长",
            "法定上限", "剩余天数", "判定", "建议"]
    for j, h in enumerate(head, 1):
        c = ws3.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    ws3.freeze_panes = "C2"
    for j, w in enumerate([9, 9, 12, 14, 10, 11, 11, 9, 9, 8, 20, 40], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w
    rows = [d for d in act if d["pe"] and (
        (d["prob_left"] is not None and d["prob_left"] >= 0)
        or d["status"] == "试用期"
        or d["prob_verdict"].startswith("超法定上限") or d["prob_verdict"] == "试用期超出合同期")]
    rows.sort(key=lambda x: (x["prob_left"] if x["prob_left"] is not None else 9999))
    for r, d in enumerate(rows, 2):
        v = d["prob_verdict"]
        if v.startswith("超法定上限"):
            hint = "改试用期到上限内；已超期履行的按超出月数准备赔偿"
        elif v == "试用期超出合同期":
            hint = "试用期必须在合同期内，改日期"
        elif d["prob_left"] < 0:
            hint = f"已结束 {-d['prob_left']} 天：补转正通知、改状态"
        elif d["prob_left"] <= PROB_REMIND:
            hint = "这几天内定：转正发通知；不转的按第二十一条书面解除"
        else:
            hint = "到期前 7 天再提醒一次"
        vals = [d["no"], d["name"], d["dept"], d["job"],
                f"{d['contract_len']} 个月" if d["contract_len"] is not None else "无固定期限",
                d["ps"], d["pe"],
                f"{d['prob_len']} 个月" if d["prob_len"] is not None else "—",
                f"{d['prob_limit']} 个月" if d["prob_limit"] is not None else "—",
                d["prob_left"], v, hint]
        for j, val in enumerate(vals, 1):
            c = ws3.cell(r, j, val)
            if j in (6, 7):
                c.number_format = "yyyy-mm-dd"
        if v.startswith("超法定上限") or v == "试用期超出合同期":
            for j in (7, 11):
                ws3.cell(r, j).fill = red
        elif d["prob_left"] is not None and d["prob_left"] <= PROB_REMIND:
            for j in (7, 10, 11):
                ws3.cell(r, j).fill = yellow

    # 四、年假
    ws4 = wb.create_sheet("年假")
    head = ["工号", "姓名", "部门", "入职日期", "累计工龄", "法定应休", "表里应休", "已休",
            "余额", "日工资", "未休折算", "提示"]
    for j, h in enumerate(head, 1):
        c = ws4.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    ws4.freeze_panes = "C2"
    for j, w in enumerate([9, 9, 12, 11, 10, 9, 9, 7, 7, 9, 11, 34], 1):
        ws4.column_dimensions[get_column_letter(j)].width = w
    rows = sorted(act, key=lambda x: (-(x["balance"] or 0), x["name"]))
    for r, d in enumerate(rows, 2):
        tips = []
        if d["balance"] is not None and d["balance"] < 0:
            tips.append("已休超过应休，先核对请假单")
        if d["ent_legal"] is not None and d["days"] is not None and d["days"] < d["ent_legal"]:
            tips.append(f"表里低于法定 {d['ent_legal']} 天")
        if d["days"] is not None and d["ent_legal"] is not None and d["days"] > d["ent_legal"]:
            tips.append("高于法定，按表里算（福利年假）")
        if d["balance"] and d["balance"] > 0:
            tips.append(f"未休折算 {money(d['unused_money'])} 元")
        vals = [d["no"], d["name"], d["dept"], d["hire"], d["tenure"], d["ent_legal"],
                d["days"], d["used"], d["balance"], d["daily"], d["unused_money"], "；".join(tips)]
        for j, v in enumerate(vals, 1):
            c = ws4.cell(r, j, v)
            if j == 4:
                c.number_format = "yyyy-mm-dd"
            elif j in (10, 11):
                c.number_format = "#,##0.00" if j == 10 else "#,##0"
            elif j in (6, 7, 8, 9):
                c.number_format = "0.0"
        if d["balance"] is not None and d["balance"] < 0:
            for j in (8, 9, 12):
                ws4.cell(r, j).fill = red

    # 五、风险
    ws5 = wb.create_sheet("风险")
    head = ["等级", "类型", "工号", "姓名", "部门", "事项", "依据", "怎么处理"]
    for j, h in enumerate(head, 1):
        c = ws5.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    ws5.freeze_panes = "C2"
    for j, w in enumerate([6, 10, 9, 14, 12, 48, 56, 56], 1):
        ws5.column_dimensions[get_column_letter(j)].width = w
    for r, rk in enumerate(risks, 2):
        d = rk["rec"]
        vals = [rk["lv"], rk["kind"], d.get("no", ""), d.get("name", ""), d.get("dept", ""),
                rk["what"], rk["basis"], rk["how"]]
        for j, v in enumerate(vals, 1):
            c = ws5.cell(r, j, v)
            if j >= 6:
                c.alignment = Alignment(wrap_text=True, vertical="top")
            elif j == 1:
                c.alignment = Alignment(horizontal="center")
        if rk["lv"] == "高":
            ws5.cell(r, 1).fill = red
        elif rk["lv"] == "中":
            ws5.cell(r, 1).fill = yellow
    if not risks:
        ws5.cell(2, 1, "·")
        ws5.cell(2, 6, "没查出风险")
    wb.save(str(out))


# ---------- 日历 ----------

def ics_esc(s):
    return (str(s).replace("\\", "\\\\").replace(";", "\\;").replace(",", "\\,")
            .replace("\r\n", "\\n").replace("\n", "\\n"))


def ics_fold(line):
    """按 75 字节折行（UTF-8 一个汉字 3 字节），续行以一个空格开头"""
    if len(line.encode("utf-8")) <= 75:
        return line
    out, cur, n = [], "", 0
    for ch in line:
        bl = len(ch.encode("utf-8"))
        if n + bl > 73:
            out.append(cur)
            cur, n = "", 1  # 续行的空格由 join 加
        cur += ch
        n += bl
    out.append(cur)
    return "\r\n ".join(out)


def ics_uid(kind, d, day):
    raw = f"{kind}|{d.get('no')}|{d.get('name')}|{day.isoformat()}"
    return hashlib.md5(raw.encode("utf-8")).hexdigest()[:24] + "@hopkit"


def write_ics(out, events):
    stamp = datetime.now().strftime("%Y%m%dT%H%M%SZ")
    lines = ["BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//Hopkit//员工台账 到期提醒//CN",
             "CALSCALE:GREGORIAN", "METHOD:PUBLISH", "X-WR-CALNAME:员工到期提醒"]
    for ev in events:
        d = ev["date"]
        lines += [
            "BEGIN:VEVENT",
            f"UID:{ics_uid(ev['kind'], ev['rec'], d)}",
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


def build_events(items, today, days):
    """日历只放今天和以后的：合同提前 days 天、试用期提前 PROB_REMIND 天；
    已经进了提醒窗口的，提醒日落在今天，别让最急的几个从日历里消失"""
    ev = []
    for d in items:
        if d["status_kind"] != "active":
            continue
        if d["end"] is not None:
            left = (d["end"] - today).days
            if left >= 0:
                rd = max(d["end"] - timedelta(days=days), today)
                extra = "；已续签 %g 次，可签无固定期限" % d["renew"] if d["open_ended"] else ""
                ev.append({
                    "kind": "合同到期", "rec": d, "date": rd,
                    "summary": f"合同到期提醒：{d['name']}（{d['dept'] or '部门没填'}）还剩 {left} 天",
                    "desc": (f"工号 {d['no'] or '—'}｜合同 {fmt_d(d['start']) or '—'} 至 {fmt_d(d['end'])}，"
                             f"还剩 {left} 天{extra}。到期前定续签还是不续；不续的提前书面通知。"),
                })
        if d["pe"] is not None:
            left = (d["pe"] - today).days
            if left >= 0:
                rd = max(d["pe"] - timedelta(days=PROB_REMIND), today)
                ev.append({
                    "kind": "试用期到期", "rec": d, "date": rd,
                    "summary": f"试用期转正提醒：{d['name']}（{d['dept'] or '部门没填'}）还剩 {left} 天",
                    "desc": (f"工号 {d['no'] or '—'}｜试用期 {fmt_d(d['ps']) or '—'} 至 {fmt_d(d['pe'])}，"
                             f"还剩 {left} 天。转正的发转正通知；不符合录用条件的，在到期前书面解除并说明理由。"),
                })
    ev.sort(key=lambda x: (x["date"], x["kind"], x["rec"].get("name") or ""))
    return ev


# ---------- Word ----------

class Doc:
    def __init__(self):
        from docx import Document
        from docx.shared import Cm
        self.d = Document()
        sec = self.d.sections[0]
        sec.page_width, sec.page_height = Cm(21), Cm(29.7)
        sec.top_margin = sec.bottom_margin = Cm(2.2)
        sec.left_margin = sec.right_margin = Cm(2.2)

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
        f.line_spacing = 1.38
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

    def table(self, head, rows, widths, size=9):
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


def risk_docx(out, items, risks, prob, today, days, src):
    d = Doc()

    def who(rec):
        parts = [str(rec.get("dept") or "").strip(), str(rec.get("no") or "").strip()]
        tail = "·".join(p for p in parts if p)
        return f"{rec.get('name') or '（没写姓名）'}（{tail}）" if tail else (rec.get("name") or "（没写姓名）")

    act = [d for d in items if d["status_kind"] == "active"]
    gone = [x for x in items if x["status_kind"] == "gone"]
    expired = [x for x in act if x["left"] is not None and x["left"] < 0]
    soon = [x for x in act if x["left"] is not None and 0 <= x["left"] <= 30]
    soon90 = [x for x in act if x["left"] is not None and 0 <= x["left"] <= 90]
    prob_soon = [x for x in act if x["prob_left"] is not None and 0 <= x["prob_left"] <= PROB_REMIND]
    prob_over = [x for x in act if x["prob_verdict"].startswith("超法定上限")]
    bal = [x for x in act if x["balance"] and x["balance"] > 0]
    over = [x for x in act if x["balance"] is not None and x["balance"] < 0]
    unsign = [x for x in act if x["unsigned"]]
    bad = [p for p in prob if p[0] == "✘"]
    warn = [p for p in prob if p[0] == "⚠"]
    rv = {lv: [r for r in risks if r["lv"] == lv] for lv in ("高", "中", "低")}

    d.p("员工台账风险清单", 20, "黑体", True, center=True, after=2)
    d.p(f"基准日 {today.isoformat()}　｜　{len(items)} 人（在职 {len(act)}、离职退休 {len(gone)}）　｜　"
        f"来源：{src}", 9.5, color=(110, 110, 110), center=True, after=10)

    d.h("一、结论")
    d.p(f"· 合同：已过期 {len(expired)} 人，30 天内到期 {len(soon)} 人，90 天内到期 {len(soon90)} 人。", after=3)
    d.p(f"· 试用期：{PROB_REMIND} 天内到期 {len(prob_soon)} 人，超法定上限 {len(prob_over)} 人。", after=3)
    d.p(f"· 年假：{len(bal)} 人有余额，合计 {sum(x['balance'] for x in bal):g} 天；"
        f"已休超过应休 {len(over)} 人。", after=3)
    d.p(f"· 用工：入职满一个月合同还没签 {len(unsign)} 人。", after=3)
    d.p(f"· 数据：必须改 {len(bad)} 条，留意 {len(warn)} 条；明细见第五部分。", after=3)
    d.p(f"· 风险合计：高 {len(rv['高'])} 条、中 {len(rv['中'])} 条、低 {len(rv['低'])} 条。", after=3)
    if expired or unsign or prob_over:
        d.p("先处理高风险：已过期还在用的、满一个月没签合同的、试用期超上限的，这三类会直接产生二倍工资、"
            "赔偿金或补缴。", 11, "黑体", True, before=4)

    for lv, title in (("高", "二、高风险：马上处理"), ("中", "三、中风险：这个月处理"),
                      ("低", "四、低风险：排进计划")):
        d.h(title)
        rows = rv[lv]
        if not rows:
            d.p("没有。")
            continue
        for i, rk in enumerate(rows, 1):
            d.p(f"{i}. 【{rk['kind']}】{who(rk['rec'])}：{rk['what']}", 10.5, "宋体", True, after=1)
            d.p(f"依据：{rk['basis']}", 9.5, after=1)
            d.p(f"怎么处理：{rk['how']}", 9.5, after=6)

    d.h("五、数据问题")
    items_prob = [p for p in prob if p[0] in ("✘", "⚠")]
    if items_prob:
        d.table(["级别", "人员", "问题", "怎么改"],
                [[p[0], f"{p[1]}（第 {p[2]} 行）", p[3], p[4]] for p in items_prob],
                [1.1, 3.4, 6.2, 6.8])
        d.hint("✘ 是必须改的（不改的话工龄、倒计时、年假都会算错）；⚠ 是要留意的数据缺口或合规问题。")
    else:
        d.p("没查出问题：日期顺序、工号、状态、月薪和社保基数都对得上。")

    d.h("六、建议动作")
    acts = []
    if bad:
        acts.append(f"先改 {len(bad)} 条 ✘：日期倒挂、工号重复、状态写错、年假超休，改完重新跑一遍。")
    if expired:
        acts.append(f"{len(expired)} 人合同已过期还在职：分清补签还是终止，今天就动；超过一个月的二倍工资风险已经产生。")
    if unsign:
        acts.append(f"{len(unsign)} 人入职满一个月还没签合同：立即补签，合同起始日写实际用工日。")
    if prob_over:
        acts.append(f"{len(prob_over)} 人试用期超过法定上限：改到上限内、书面确认转正日，"
                    "已超期履行的按月薪准备赔偿。")
    if prob_soon:
        acts.append(f"{len(prob_soon)} 人试用期 7 天内到期：定转正还是解除，解除的留好不符合录用条件的证据。")
    if soon90:
        acts.append(f"{len(soon90)} 人 90 天内合同到期：按到期日倒排续签谈判，负责人给到人。")
    if bal:
        acts.append(f"{len(bal)} 人年假有余额，合计 {sum(x['balance'] for x in bal):g} 天：做排休表，"
                    "确实排不开的年末按 300%（额外 200%）折算并留书面同意。")
    acts.append("把「到期提醒.ics」导入手机或 Outlook：合同提前 30 天、试用期提前 7 天各一条。")
    for i, t in enumerate(acts, 1):
        d.p(f"{i}. {t}", 11, after=3)

    d.h("七、口径和没算的")
    for t in [
        f"统计基准日 {today.isoformat()}；合同提醒窗口 {days} 天，试用期提醒窗口 {PROB_REMIND} 天。",
        "工龄 = 入职日期到今天，按整年 + 整月算（不满一个月舍去）；年假分档用「参加工作日期」算累计工龄，"
        "表里没有这一列的按入职日期算。",
        "合同档位：剩余天数 <0 已过期，≤30 天、≤60 天、≤90 天各一档，其余为 90 天以上。",
        "试用期上限：合同 3 个月以下不得约定；3 个月–1 年 ≤1 个月；1–3 年 ≤2 个月；3 年以上或无固定期限 ≤6 个月。",
        "年假：累计工龄不满 1 年的，按当年在本单位剩余日历天数 ÷ 365 × 5 折算（不足 1 天不享受）；"
        "满 1 年不满 10 年 5 天、满 10 年不满 20 年 10 天、满 20 年 15 天。表里填的年假天数高于法定的按表里算，"
        "低于法定按法定算并标出来。",
        "未休折算 = 余额 × 日工资（月薪 ÷ 21.75）× 200%：法定是按 300% 支付，其中含正常工作期间工资，"
        "所以这里算的是额外要补的 200%。",
        "社保基数偏差 =（基数 − 月薪）÷ 月薪，超过 ±10% 标「待核」；实际申报还要受当地社平工资 60%–300% 的上下限约束。",
        "入职满一个月没签书面合同算「用工风险」，二倍工资从满一个月的次日起算。",
        "不算的：经济补偿金、加班费、个税、社保补缴金额、竞业限制补偿；这些要结合工资明细和当地规定单独算。",
    ]:
        d.p("· " + t)
    d.p()
    d.hint(DISCLAIM)
    d.save(out)


# ---------- 命令 ----------

def base_date(a):
    if getattr(a, "today", None):
        d = parse_date(a.today)
        if d is None:
            raise hk.UserError("--today 要写成 2026-06-30 这样")
        return d
    return date.today()


def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    rows, sheet = read_rows(f, getattr(a, "sheet", None))
    hrow, cols = find_header(rows)
    if hrow is None or "name" not in cols:
        raise hk.UserError("没认出「姓名」列：表头写上 姓名 / 员工姓名，表头放在前几行，别合并单元格")
    if "hire" not in cols:
        raise hk.UserError("没认出「入职日期」列：工龄、年假、用工风险都靠它算，"
                           "表头写成 入职日期 / 入职时间")
    head = rows[hrow] or []
    units = {}
    for k in ("salary", "base"):
        if k in cols and cols[k] < len(head):
            units[k] = unit_of(head[cols[k]])
    recs = parse_rows(rows, hrow, cols, units)
    if not recs:
        raise hk.UserError("表头认出来了，但一个人也没读到：检查是不是从表头下面就开始空着")
    today = base_date(a)
    items = [enrich(r, today) for r in recs]
    prob = validate(items, cols, today)
    return f, sheet, cols, items, prob, today


def cmd_ledger(a):
    f, sheet, cols, items, prob, today = load(a)
    days = a.days
    risks = build_risks(items, today, days)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(out_dir / "员工台账.xlsx")
    ics = hk.new_path(out_dir / "到期提醒.ics")
    doc = hk.new_path(out_dir / "风险清单.docx")

    meta = [f"数据来源：{f.name}（工作表「{sheet}」），按 {today.isoformat()} 算好；表改过之后要重新跑。",
            "工龄、年假折算、社保偏差的算法见风险清单第七部分。"]
    ledger_xlsx(xls, items, risks, today, days, meta)
    events = build_events(items, today, days)
    write_ics(ics, events)
    risk_docx(doc, items, risks, prob, today, days, f"{f.name} · {sheet}")

    act = [d for d in items if d["status_kind"] == "active"]
    gone = [d for d in items if d["status_kind"] == "gone"]
    expired = [d for d in act if d["left"] is not None and d["left"] < 0]
    due = sorted([d for d in act if d["left"] is not None and 0 <= d["left"] <= 90], key=lambda x: x["left"])
    prob_due = [d for d in act if d["pe"] and (
        (d["prob_left"] is not None and d["prob_left"] >= 0)
        or d["status"] == "试用期"
        or d["prob_verdict"].startswith("超法定上限") or d["prob_verdict"] == "试用期超出合同期")]
    bal = sorted([d for d in act if d["balance"] and d["balance"] > 0], key=lambda x: -x["balance"])
    bad = [p for p in prob if p[0] == "✘"]

    print(f"读表：{f.name}（工作表「{sheet}」）　{len(items)} 人（在职 {len(act)}、离职退休 {len(gone)}）")
    print(f"基准日 {today.isoformat()}　合同提醒窗口 {days} 天　试用期提醒 {PROB_REMIND} 天")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(ROLE_NAME[r] for r in ROLE_ORDER if r in cols))

    print(f"\n一、合同到期（已过期 {len(expired)}，90 天内 {len(due)}）")
    rows = [[d["name"], d["dept"] or "—", fmt_d(d["end"]), d["left"], d["tier"],
             "可签无固定期限" if d["open_ended"] else ""] for d in expired + due]
    if rows:
        print_table(["姓名", "部门", "到期日", "剩余", "档位", "提示"], rows)
    else:
        print("  没有 90 天内到期的。")

    print(f"\n二、试用期（超上限 {sum(1 for d in act if d['prob_verdict'].startswith('超法定上限'))}，"
          f"{PROB_REMIND} 天内到期 {sum(1 for d in act if d['prob_left'] is not None and 0 <= d['prob_left'] <= PROB_REMIND)}）")
    rows = [[d["name"], d["dept"] or "—", fmt_d(d["pe"]), d["prob_left"], d["prob_verdict"]]
            for d in sorted(prob_due, key=lambda x: (x["prob_left"] is None, x["prob_left"] or 0))]
    if rows:
        print_table(["姓名", "部门", "试用期到期", "剩余", "判定"], rows)
    else:
        print("  没有快到期或超上限的。")

    print(f"\n三、年假（有余额 {len(bal)} 人，合计 {sum(d['balance'] for d in bal):g} 天，"
          f"折算约 {money(sum(d['unused_money'] for d in bal))} 元）")
    if bal:
        print_table(["姓名", "部门", "工龄", "应休", "已休", "余额", "未休折算"],
                    [[d["name"], d["dept"] or "—", d["tenure"], f"{d['ent']:g}", f"{d['used']:g}",
                      f"{d['balance']:g}", money(d["unused_money"])] for d in bal[:8]] +
                    ([["（还有 %d 人，见年假页）" % (len(bal) - 8), "", "", "", "", "", ""]] if len(bal) > 8 else []))
    else:
        print("  没有余额。")

    print(f"\n四、风险：高 {sum(1 for r in risks if r['lv'] == '高')}、中 {sum(1 for r in risks if r['lv'] == '中')}、"
          f"低 {sum(1 for r in risks if r['lv'] == '低')}（明细在风险清单.docx）")
    for r in risks[:6]:
        print(f"  【{r['lv']}·{r['kind']}】{r['rec'].get('name', '')}：{r['what']}")

    print(f"\n数据检查：✘ {len(bad)} 条，⚠ {sum(1 for p in prob if p[0] == '⚠')} 条"
          + (f"（先跑 check 看怎么改）" if bad else ""))

    print("\n已生成：")
    print(f"  {xls}")
    print("    5 张表：总览（一行一人，工龄/剩余天数/年假余额/提示）、合同到期（90 天内 + 已过期）、"
          "试用期、年假、风险")
    print(f"  {ics}")
    print(f"    {len(events)} 条日历：合同 {sum(1 for e in events if e['kind'] == '合同到期')}、"
          f"试用期 {sum(1 for e in events if e['kind'] == '试用期到期')}")
    print(f"  {doc}")
    print("    七个部分：结论、高/中/低风险（每条写依据和怎么处理）、数据问题、建议动作、口径")
    print("\n日历只放今天以后的事件；已过期的在台账和风险清单里。台账是管理参考，具体以劳动合同和当地规定为准。")
    return 0


def cmd_check(a):
    f, sheet, cols, items, prob, today = load(a)
    bad = [p for p in prob if p[0] == "✘"]
    warn = [p for p in prob if p[0] == "⚠"]
    info = [p for p in prob if p[0] == "·"]

    print(f"员工数据检查：{f.name}（工作表「{sheet}」）　{len(items)} 人　基准日 {today.isoformat()}")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(ROLE_NAME[r] for r in ROLE_ORDER if r in cols))
    for role in ("name", "hire"):
        if role not in cols:
            print(f"  ✘ 缺列：{ROLE_NAME[role]}")
    if "end" not in cols:
        print("  ⚠ 没有「合同到期日」列：合同倒计时和到期提醒做不了，年假和社保部分照常")
    print()

    def dump(items_, tag, head):
        if not items_:
            print(f"{tag} {head}（0）")
            return
        print(f"{tag} {head}（{len(items_)}）")
        for i, (lv, nm, rn, what, fix) in enumerate(items_, 1):
            print(f"  {i}. {nm}（第 {rn} 行）　{what}")
            print(f"     怎么改：{fix}")

    dump(bad, "✘", "必须改：不改的话工龄、倒计时、年假都会算错")
    print()
    dump(warn, "⚠", "留意：数据缺口和合规风险")
    print()
    dump(info, "·", "看情况：提醒一下，不算错")

    print(f"\n合计：{len(items)} 人，✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
    if bad:
        print("先把 ✘ 改掉，再跑 ledger；不然台账里的倒计时和年假余额都不可信。")
    else:
        print("✘ 没有；可以跑 ledger 出台账、日历和风险清单。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    today = base_date(a)

    def dt(m=0, d=0):
        return add_months(today, int(m)) + timedelta(days=int(d))

    def long(no, name, dept, job, hire_m, L, D, salary, base, used, renew, status):
        """有续签的老员工：合同从到期日往回推 L 个月"""
        cend = dt(0, D)
        cstart = add_months(cend, -L)
        hire = dt(-hire_m)
        return [no, name, dept, job, hire, cstart, cend, None, None, salary, base, None, used, renew, status]

    def new(no, name, dept, job, hire_days, prob_m, L, salary, base, used, status):
        """新入职：合同和试用期都从入职日起算"""
        hire = today - timedelta(days=hire_days)
        pe = add_months(hire, prob_m) if prob_m else None
        return [no, name, dept, job, hire, hire, add_months(hire, L), hire if prob_m else None, pe,
                salary, base, None, used, 0, status]

    rows = [
        long("A001", "王建国", "综合管理部", "总经理", 264, 36, 45, 38000, 38000, 8, 2, "在职"),
        long("A002", "李秀兰", "财务部", "财务经理", 132, 36, 213, 22000, 22000, 6, 1, "在职"),
        long("A003", "张伟", "技术部", "技术总监", 96, 36, 122, 30000, 26000, 5, 1, "在职"),
        long("A004", "刘洋", "销售部", "销售经理", 84, 36, 18, 18000, 18000, 5, 1, "在职"),
        long("A005", "陈静", "生产部", "车间主任", 72, 36, 55, 12000, 12000, 4, 1, "在职"),
        long("A006", "杨帆", "客服部", "客服主管", 60, 24, 27, 9000, 9000, 5, 1, "在职"),
        long("A007", "赵明", "技术部", "后端工程师", 48, 36, 396, 25000, 25000, 4, 1, "在职"),
        long("A008", "孙丽", "财务部", "会计", 42, 36, 304, 11000, 11000, 3, 1, "在职"),
        long("A009", "周强", "生产部", "班组长", 36, 36, 243, 8500, 8500, 3, 1, "在职"),
        long("A010", "吴敏", "销售部", "销售代表", 30, 24, 608, 12000, 11000, 2, 1, "在职"),
        long("A011", "郑凯", "技术部", "前端工程师", 28, 24, 517, 20000, 20000, 2, 1, "在职"),
        long("A012", "冯雪", "客服部", "客服专员", 24, 24, 699, 7500, 7500, 2, 1, "在职"),
        long("A013", "何军", "生产部", "操作工", 22, 24, 639, 6500, 6500, 1, 1, "离职"),
        long("A014", "许倩", "综合管理部", "人事专员", 20, 24, 578, 8000, 8000, 2, 1, "在职"),
        long("A015", "曹阳", "销售部", "销售代表", 24, 24, 15, 13000, 13000, 3, 0, "在职"),
        long("A016", "邓超", "技术部", "测试工程师", 16, 12, 120, 15000, 13000, 1, 1, "在职"),
        long("A017", "袁媛", "财务部", "出纳", 14, 12, 300, 7000, 7000, 1, 1, "离职"),
        long("A018", "付强", "生产部", "设备维修", 12, 12, 300, 9000, 9000, 1, 1, "在职"),
        long("A019", "彭丽", "客服部", "客服专员", 10, 12, 60, 7200, 7200, 2, 0, "在职"),
        new("A020", "王小雨", "综合管理部", "行政专员", 85, 3, 36, 8000, 8000, 0, "试用期"),
        new("A021", "李浩然", "技术部", "前端工程师", 40, 3, 36, 16000, 16000, 0, "试用期"),
        new("A022", "赵子涵", "生产部", "质检员", 150, 3, 24, 7500, 7500, 0, "试用期"),
        ["A023", "周文", "销售部", "销售代表", today - timedelta(days=75), None, None, None, None,
         14000, 14000, None, 0, 0, "在职"],
        long("A024", "孙悦", "财务部", "会计助理", 10, 12, 60, 7800, 7800, 6, 0, "在职"),
        long("A025", "马丽", "客服部", "客服专员", 20, 24, 450, 7600, 7600, 1, 1, "在册"),
        long("A010", "钱峰", "技术部", "运维工程师", 30, 24, 365, 17000, 17000, 2, 1, "在职"),
        long("A027", "陈立", "生产部", "操作工", 45, 36, -20, 7000, 7000, 2, 1, "在职"),
        long("A028", "林娜", "客服部", "客服专员", 12, 12, 3, 6800, 6800, 1, 0, "在职"),
        long("A029", "高翔", "销售部", "大客户经理", 60, 24, 70, 16000, 16000, 3, 2, "在职"),
        ["A030", "唐悦", "综合管理部", "行政主管", today - timedelta(days=122), None, None, None, None,
         7600, 7600, None, 0, 0, "在职"],
    ]
    # 唐悦：入职 4 个月、试用期 3 个月（已过），合同从入职日起 3 年
    r = rows[-1]
    r[5], r[6], r[7], r[8] = r[4], add_months(r[4], 36), r[4], add_months(r[4], 3)

    # 年假天数按法定标准填（累计工龄用入职日期算）
    for r in rows:
        if r[11] is None:
            r[11] = statutory_days(r[4], None, today)

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "员工信息.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "员工信息.xlsx"
    out = hk.new_path(out)

    wb = Workbook()
    ws = wb.active
    ws.title = "员工信息"
    ws["A1"] = "示例员工信息表（姓名、工号、日期、金额都是编的，只用来试 check / ledger）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["工号", "姓名", "部门", "岗位", "入职日期", "合同起始日", "合同到期日",
            "试用期起始日", "试用期到期日", "月薪（元）", "社保基数（元）", "年假天数",
            "已休年假", "续签次数", "状态"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(rows, 3):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            if j in (5, 6, 7, 8, 9):
                c.number_format = "yyyy-mm-dd"
            elif j in (10, 11):
                c.number_format = "#,##0"
            elif j in (12, 13):
                c.number_format = "0.0"
            elif j == 14:
                c.number_format = "0"
    for j, w in enumerate([9, 10, 12, 14, 12, 12, 12, 12, 12, 11, 13, 9, 9, 9, 9], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C3"
    wb.save(str(out))

    print(f"已存：{out}")
    print(f"这份示例有 {len(rows)} 人（在职 {sum(1 for r in rows if r[14] not in ('离职', '退休'))}），"
          "故意留了 6 处问题，用来试 check 能不能找出来：")
    print("  1. A010 工号重复：吴敏和钱峰都是 A010")
    print("  2. 赵子涵：2 年合同约了 3 个月试用期，法定上限 2 个月")
    print("  3. 孙悦：已休 6 天年假，应休只有 4 天（累计工龄不满 1 年按比例折算）")
    print("  4. 周文：入职 75 天，合同起始日和到期日都没填，用工风险")
    print("  5. 张伟、邓超：社保基数比月薪低 13%，待核")
    print("  6. 马丽：状态写成「在册」，认不出")
    print(f"\n其他数据是正常的：以 {today.isoformat()} 算，有合同已过期 20 天的、18 天内到期的、"
          "45 天内到期的、试用期 5 天后到期的，还有续签 2 次可签无固定期限的。")
    print("\n接着跑：check 员工信息.xlsx　和　ledger 员工信息.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读员工信息表、能写员工台账 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '?')}：能写风险清单 Word")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    print("日历 .ics 是手写的，只用标准库，不需要额外装包。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="hl.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("ledger", help="出员工台账 Excel、到期提醒日历和风险清单 Word")
    c.add_argument("file")
    c.add_argument("--sheet", help="Excel 里第几张表")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c.add_argument("--days", type=int, default=DEFAULT_DAYS, help="合同到期前多少天提醒（默认 30）")
    c.add_argument("--today", help="按哪天算（默认今天），试数据时用")
    c = s.add_parser("check", help="查员工表：日期、工号、状态、试用期上限、年假、社保基数")
    c.add_argument("file")
    c.add_argument("--sheet")
    c.add_argument("--today", help="按哪天算（默认今天）")
    c = s.add_parser("sample", help="造一份 30 人的示例员工表，故意留 6 处问题")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    c.add_argument("--today", help="按哪天算（默认今天）")
    return hk.run(p, {"ledger": cmd_ledger, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
