"""劳动争议测算·赔偿计算·仲裁材料：读「员工情况」Excel（姓名、岗位、入职/离职日期、离职前 12 个月
平均工资、当地社平工资三倍、是否签书面合同、未签合同月数、加班小时、年休假、离职原因），按
《劳动合同法》《劳动法》的常见口径分项测算经济补偿 N、代通知金、违法解除赔偿金 2N、未签书面合同
二倍工资差额、加班费、未休年假折算，出《劳动争议测算.xlsx》《仲裁请求清单.docx》《证据清单.xlsx》。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import calendar
import re
import sys
import unicodedata
from datetime import date, datetime
from pathlib import Path

import hk_route as hk

DISCLAIM = ("以上是按你填的表和常见裁判口径算出来的测算参考，不构成法律意见，也不代表仲裁委、法院会这么裁。"
            "社平工资、最低工资、年休假天数、仲裁时效各地各年都有差别，金额以仲裁委、法院认定为准；"
            "争议大的案子请找当地法律援助中心或执业律师。")

WAGE_DAYS = 21.75          # 月计薪天数（劳社部发〔2008〕3 号）
OT_CAP = 36                # 每月加班上限（劳动法第 41 条）
DOUBLE_MAX = 11            # 二倍工资差额最多 11 个月
YEAR_CAP = 12              # 高收入者经济补偿年限最多 12 年

REASON_LABEL = {
    "negotiate": "协商一致（公司提出）",
    "illegal": "公司违法解除",
    "quit": "个人辞职",
    "expire": "合同到期不续",
    "notice40": "第 40 条辞退（未提前 30 天通知）",
}

ROLE_NAME = {
    "name": "姓名", "post": "岗位", "hire": "入职日期", "leave": "离职日期",
    "wage": "离职前12个月平均工资", "cap": "当地社平工资三倍", "signed": "是否签书面合同",
    "unsigned": "未签合同月数", "ot_day": "平时加班小时", "ot_weekend": "周末加班小时",
    "ot_holiday": "法定节假日加班小时", "days": "当年应休年假", "used": "已休年假",
    "reason": "离职原因",
}
ROLE_ORDER = ["name", "post", "hire", "leave", "wage", "cap", "signed", "unsigned",
              "ot_day", "ot_weekend", "ot_holiday", "days", "used", "reason"]
NUM_ROLES = ("wage", "cap", "unsigned", "ot_day", "ot_weekend", "ot_holiday", "days", "used")

ALIASES = {
    "name": ["员工姓名", "劳动者姓名", "职工姓名", "姓名", "员工", "名字", "name"],
    "post": ["工作岗位", "岗位", "职位", "职务", "工种", "部门", "post"],
    "hire": ["入职日期", "入职时间", "到岗日期", "到岗时间", "入职", "用工之日", "起始日期", "hire"],
    "leave": ["离职日期", "离职时间", "解除日期", "终止日期", "解除时间", "离职", "离岗日期", "leave"],
    "wage": ["离职前12个月平均工资", "离职前十二个月平均工资", "前12个月平均工资", "月平均工资",
             "平均工资", "月工资标准", "月工资", "工资标准", "工资", "wage"],
    "cap": ["当地社平工资三倍", "社平工资三倍", "社会平均工资三倍", "社平三倍", "三倍社平",
            "社平工资3倍", "社平工资×3", "社平三倍工资", "cap"],
    "signed": ["是否签订书面劳动合同", "是否签书面合同", "是否签订书面合同", "签书面合同",
               "是否签合同", "书面合同", "签合同", "signed"],
    "unsigned": ["未签合同月数", "未签书面合同月数", "未签劳动合同月数", "未签月数", "未签合同月份数",
                 "unsigned"],
    "ot_day": ["平时加班小时", "工作日加班小时", "平日加班小时", "平时加班", "工作日加班", "ot_day"],
    "ot_weekend": ["周末加班小时", "休息日加班小时", "双休日加班小时", "周末加班", "休息日加班",
                   "ot_weekend"],
    "ot_holiday": ["法定节假日加班小时", "节假日加班小时", "法定假日加班小时", "法定节假日加班",
                   "节假日加班", "ot_holiday"],
    "days": ["当年应休年假", "应休年假", "应休年休假", "年假应休", "应休天数", "年假天数", "年假", "days"],
    "used": ["已休年假", "已休年休假", "年假已休", "已休天数", "已休", "used"],
    "reason": ["离职原因", "解除原因", "终止原因", "离职类型", "离职情形", "原因", "reason"],
}


# ---------- 小工具 ----------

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


def fmt_money(x):
    if x is None:
        return "—"
    return f"{x:,.2f}".rstrip("0").rstrip(".") if abs(x - round(x)) > 0.005 else f"{x:,.0f}"


def norm(s):
    t = str(s or "").replace("　", " ").strip().lower()
    t = re.sub(r"[\s ]+", "", t)
    t = re.sub(r"[（(][^）)]*[）)]", "", t)
    return t.replace("：", "").replace(":", "").replace("*", "")


def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "").replace("￥", "").replace("¥", "")
    s = s.replace("元", "").replace("个月", "").replace("月", "").replace("小时", "")
    s = s.replace("天", "").replace(" ", "").replace("　", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--"):
        return None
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


def to_date(v):
    """认日期：'2024-06-01'、'2024/6/1'、'2024年6月1日'、'20240601'、Excel 日期都认。
    返回 (日期或 None, 是否只写到了月)。"""
    if v is None or isinstance(v, bool):
        return None, False
    if isinstance(v, datetime):
        return v.date(), False
    if isinstance(v, date):
        return v, False
    if isinstance(v, (int, float)):
        x = int(v)
        s = str(x)
        if len(s) == 8 and 19000101 <= x <= 21001231:
            try:
                return date(int(s[:4]), int(s[4:6]), int(s[6:8])), False
            except ValueError:
                return None, False
        if 20000 <= x <= 60000:
            try:
                from openpyxl.utils.datetime import from_excel
                return from_excel(x).date(), False
            except Exception:  # noqa: BLE001
                return None, False
        return None, False
    s = str(v).strip()
    if not s:
        return None, False
    m = re.fullmatch(r"(\d{4})(\d{2})(\d{2})", s)
    if m:
        try:
            return date(int(m.group(1)), int(m.group(2)), int(m.group(3))), False
        except ValueError:
            return None, False
    m = re.search(r"((?:19|20)\d{2})\s*[-/.年]\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})", s)
    if m:
        try:
            return date(int(m.group(1)), int(m.group(2)), int(m.group(3))), False
        except ValueError:
            return None, False
    m = re.search(r"((?:19|20)\d{2})\s*[-/.年]\s*(\d{1,2})\s*月?\s*$", s)
    if m:
        try:
            return date(int(m.group(1)), int(m.group(2)), 1), True
        except ValueError:
            return None, False
    return None, False


def add_months(d, n):
    y = d.year + (d.month - 1 + n) // 12
    m = (d.month - 1 + n) % 12 + 1
    day = min(d.day, calendar.monthrange(y, m)[1])
    return date(y, m, day)


def service(d0, d1):
    """在职时长：返回 (整月数, 经济补偿年限 N, 说明)，N 满 1 年算 1 个月，6 个月以上不满 1 年按 1 年，
    不满 6 个月算半个月。"""
    mt = (d1.year - d0.year) * 12 + (d1.month - d0.month)
    while mt > 0 and add_months(d0, mt) > d1:
        mt -= 1
    while add_months(d0, mt + 1) <= d1:
        mt += 1
    years, rem = divmod(mt, 12)
    has_extra = d1 > add_months(d0, mt)
    if rem >= 6:
        n = years + 1.0
        rule = f"满 {years} 年 + 余 {rem} 个月（满 6 个月按 1 年）"
    elif rem > 0 or has_extra:
        n = years + 0.5
        rule = f"满 {years} 年 + 余 {rem} 个月（不满 6 个月按半个月）"
    else:
        n = float(years)
        rule = f"整 {years} 年"
    if n == 0 and d1 > d0:
        n = 0.5
        rule = "不满 6 个月（按半个月）"
    text = f"{d0.isoformat()} 至 {d1.isoformat()}，{mt // 12} 年 {mt % 12} 个月；{rule}"
    return mt, n, text


def reason_kind(s):
    t = str(s or "").strip()
    if not t:
        return None
    if re.search(r"违法|非法|强行|没有任何理由|无理由", t):
        return "illegal"
    if re.search(r"未提前|代通知|不能胜任|客观情况|医疗期满|裁员|第?\s*40\s*条|四十条", t):
        return "notice40"
    if re.search(r"协商|一致", t):
        return "negotiate"
    if re.search(r"到期|不续|终止", t):
        return "expire"
    if re.search(r"个人|辞职|主动|自离|本人提出", t):
        return "quit"
    return None


def yesno(v):
    t = norm(v)
    if not t:
        return None
    if t in ("是", "有", "y", "yes", "true", "1", "签了", "已签", "签订", "已签订"):
        return True
    if t in ("否", "没有", "无", "n", "no", "false", "0", "未签", "没签"):
        return False
    if "未签" in t or "没签" in t or t.startswith("否") or t.startswith("无"):
        return False
    if "已签" in t or "签了" in t or t.startswith("是"):
        return True
    return None


# ---------- 读表 ----------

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
            if i in used or not h:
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
        if "name" not in cols:
            continue
        score = len(cols) + (3 if "wage" in cols else 0) + (2 if "hire" in cols else 0)
        if score > best[0]:
            best = (score, i, cols)
    return best[1], best[2]


def load(f, sheet=None):
    from openpyxl import load_workbook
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
        for nm in names:
            rows = [list(r) for r in wb[nm].iter_rows(values_only=True)]
            if not rows:
                continue
            hrow, cols = find_header(rows)
            if hrow is None:
                continue
            score = len(cols) + (3 if "wage" in cols else 0) + (2 if "hire" in cols else 0)
            if best is None or score > best[0]:
                best = (score, nm, rows, hrow, cols)
        if best is None:
            raise hk.UserError("没找到员工情况表：表头第一行要有「姓名」「入职日期」「离职日期」"
                               "「离职前12个月平均工资」「离职原因」这几列")
        return best[2], best[1], best[3], best[4]
    finally:
        wb.close()


def data_rows(rows, hrow):
    return [i for i in range(hrow + 1, len(rows))
            if rows[i] and any(c is not None and str(c).strip() != "" for c in rows[i])]


def cell(rows, rn, cols, role):
    i = cols.get(role)
    if i is None:
        return None
    r = rows[rn]
    return r[i] if i < len(r) else None


def parse_person(rows, rn, cols):
    name = str(cell(rows, rn, cols, "name") or "").strip()
    hire, hire_loose = to_date(cell(rows, rn, cols, "hire"))
    leave, leave_loose = to_date(cell(rows, rn, cols, "leave"))
    p = {"row": rn + 1, "name": name,
         "post": str(cell(rows, rn, cols, "post") or "").strip(),
         "hire": hire, "hire_loose": hire_loose,
         "leave": leave, "leave_loose": leave_loose,
         "hire_raw": str(cell(rows, rn, cols, "hire") or "").strip(),
         "leave_raw": str(cell(rows, rn, cols, "leave") or "").strip(),
         "reason_raw": str(cell(rows, rn, cols, "reason") or "").strip()}
    for role, key in (("wage", "wage"), ("cap", "cap"), ("unsigned", "unsigned"),
                      ("ot_day", "ot_day"), ("ot_weekend", "ot_weekend"),
                      ("ot_holiday", "ot_holiday"), ("days", "days"), ("used", "used")):
        p[key] = to_num(cell(rows, rn, cols, role))
        p[key + "_raw"] = cell(rows, rn, cols, role)
    raw_signed = cell(rows, rn, cols, "signed")
    p["signed"] = yesno(raw_signed)
    p["signed_raw"] = str(raw_signed or "").strip()
    p["kind"] = reason_kind(p["reason_raw"])
    return p


# ---------- 校验 ----------

def validate(p):
    """返回 [(级别, 说明, 怎么改)]；级别 ✘ 会挡住测算，⚠ 是提醒，· 是说明。"""
    out = []
    if not p["name"]:
        out.append(("✘", f"第 {p['row']} 行没有姓名", "补上姓名；一个人一行，同名要加区分（如「张伟（生产）」）。"))
    if p["hire"] is None:
        out.append(("✘", f"第 {p['row']} 行入职日期认不出：{p['hire_raw'] or '空着'}",
                    "写成 2021-03-15 或 2021年3月15日；Excel 里设成「日期」格式也行。认不出就没法算工龄。"))
    elif p["hire_loose"]:
        out.append(("⚠", f"第 {p['row']} 行入职日期只写到月（{p['hire_raw']}），按当月 1 日算",
                    "补上具体哪一天：6 个月、1 年这些界限是按天卡的，差几天年限可能差半个月。"))
    if p["leave"] is None:
        out.append(("✘", f"第 {p['row']} 行离职日期认不出：{p['leave_raw'] or '空着'}",
                    "写成 2025-09-30；还没离职的按「打算主张到哪天」填，并在备注里写明。"))
    elif p["leave_loose"]:
        out.append(("⚠", f"第 {p['row']} 行离职日期只写到月（{p['leave_raw']}），按当月 1 日算",
                    "补上具体哪一天：写月末还是月初，工龄可能差半个月。"))
    if p["hire"] and p["leave"] and p["leave"] < p["hire"]:
        out.append(("✘", f"第 {p['row']} 行日期倒挂：入职 {p['hire']}，离职 {p['leave']}",
                    "离职日期不可能早于入职日期：把两个日期调过来，或者确认是不是填错了人的那一行。"))
    elif p["hire"] and p["leave"] and p["leave"] == p["hire"]:
        out.append(("⚠", f"第 {p['row']} 行入职和离职是同一天",
                    "确认是不是试用期几天就走；不满 6 个月按半个月补偿，但要有用工证据。"))

    if p["wage"] is None:
        out.append(("⚠", f"第 {p['row']} 行工资没填（{p['wage_raw'] if p['wage_raw'] not in (None, '') else '空着'}）",
                    f"补上离职前 12 个月的平均应发工资（含奖金、津贴、加班费的月均值）；"
                    f"补之前这行会显示「待确认」，不参与合计。"))
    elif p["wage"] <= 0:
        out.append(("✘", f"第 {p['row']} 行工资是 {fmt_money(p['wage'])}",
                    "工资不能是 0 或负数：填应发工资（税前、含奖金津贴），确实没发工资要在备注里说明，"
                    "否则算出来的补偿金全是 0。"))

    if p["cap"] is not None and p["cap"] <= 0:
        out.append(("✘", f"第 {p['row']} 行社平工资三倍是 {fmt_money(p['cap'])}",
                    "填当地上年度职工月平均工资的 3 倍（人社局每年公布）；没有就留空，按不封顶算。"))
    if p["cap"] is not None and p["wage"] and 0 < p["cap"] < p["wage"] * 0.3:
        out.append(("⚠", f"第 {p['row']} 行社平三倍 {fmt_money(p['cap'])} 比工资低太多（工资 {fmt_money(p['wage'])}）",
                    "确认填的是「三倍」不是「一倍」；填错会把补偿基数压得很低。"))

    if p["signed"] is None and p["signed_raw"]:
        out.append(("⚠", f"第 {p['row']} 行「是否签书面合同」认不出：{p['signed_raw']}",
                    "只写「是」或「否」；写「未签」「已签」也认，别写「签了但没给本人」这种长句。"))
    if p["unsigned"] is not None and p["unsigned"] < 0:
        out.append(("✘", f"第 {p['row']} 行未签合同月数是负数（{p['unsigned']}）",
                    "改成 0 或实际月数；没有未签就写 0。"))
    if p["unsigned"] is not None and p["unsigned"] > DOUBLE_MAX:
        out.append(("·", f"第 {p['row']} 行未签合同月数 {p['unsigned']:.0f} 个月，超过 11 个月",
                    "法定的二倍工资差额最多 11 个月（自用工满 1 个月的次日至满 1 年前一日），"
                    "测算按 11 个月算，多的不算。"))
    if p["signed"] is True and p["unsigned"]:
        out.append(("⚠", f"第 {p['row']} 行写着「已签书面合同」，但未签月数填了 {p['unsigned']:.0f}",
                    "两个对不上：已签就把未签月数改成 0；确实有一段时间没签，把「是否签」改成「否」。"))
    if p["signed"] is False and not p["unsigned"]:
        out.append(("⚠", f"第 {p['row']} 行写着「未签书面合同」，但未签月数空着或 0",
                    "补上实际未签的月数（最多 11）；不补的话二倍工资差额会算成 0。"))

    for role, label in (("ot_day", "平时加班"), ("ot_weekend", "周末加班"), ("ot_holiday", "法定节假日加班")):
        if p[role] is not None and p[role] < 0:
            out.append(("✘", f"第 {p['row']} 行{label}小时是负数（{p[role]}）",
                        "小时数不能为负：没有这种加班就写 0；调休、抵扣的在备注里说明，别用负数。"))

    for role, label in (("days", "当年应休年假"), ("used", "已休年假")):
        if p[role] is not None and p[role] < 0:
            out.append(("✘", f"第 {p['row']} 行{label}是负数（{p[role]}）",
                        "天数不能为负：没有就写 0。年假按当年度在职天数折算，不满 1 整天的不计。"))
    if (p["days"] is not None and p["used"] is not None and p["days"] >= 0 and p["used"] >= 0
            and p["used"] > p["days"]):
        out.append(("⚠", f"第 {p['row']} 行已休年假 {p['used']:.0f} 天，多于应休 {p['days']:.0f} 天",
                    "多休的部分不扣钱，但未休年假按 0 算；确认是不是把去年的年假算进来了。"))

    if p["kind"] is None:
        out.append(("✘", f"第 {p['row']} 行离职原因认不出：{p['reason_raw'] or '空着'}",
                    "写「协商一致」「公司违法解除」「个人辞职」「合同到期不续」之一；"
                    "第 40 条辞退（不能胜任、客观情况变化）且没提前 30 天通知的，写「公司辞退（未提前30天通知）」。"))

    if p["hire"] and p["leave"] and p["leave"] > p["hire"]:
        mt, _, _ = service(p["hire"], p["leave"])
        if p["unsigned"] and p["unsigned"] > mt + 1:
            out.append(("⚠", f"第 {p['row']} 行未签月数 {p['unsigned']:.0f} 个月，比在职时长还长",
                        "未签月数不能超过在职月数；核一下入职日期或未签月数。"))
        ot = sum(x for x in (p["ot_day"], p["ot_weekend"], p["ot_holiday"]) if x)
        if ot > 0:
            span = min(max(1, mt), 12)
            avg = ot / span
            if avg > OT_CAP:
                out.append(("⚠", f"第 {p['row']} 行加班合计 {ot:.0f} 小时，按 {span} 个月摊每月 {avg:.1f} 小时，"
                                 f"超过每月 36 小时",
                            "超过法定上限说明这段加班本身不合法，仲裁也可能质疑工时是否真实；"
                            "准备原始考勤和加班审批，按实际发生的月份分摊，别把几年的加班堆成一个总数。"))
    return out


def table_issues(rows, hrow, cols):
    out = []
    if "hire" not in cols or "leave" not in cols:
        out.append(("✘", "没认出入职或离职日期列",
                    "表头写「入职日期」「离职日期」，值写成 2021-03-15；没有日期算不了工龄，什么都算不了。"))
    if "wage" not in cols:
        out.append(("✘", "没认出工资列",
                    "表头写「离职前12个月平均工资」（写「月工资」「平均工资」也认）；没有工资什么都算不了。"))
    if "reason" not in cols:
        out.append(("✘", "没认出离职原因列",
                    "加一列「离职原因」，填「协商一致」「公司违法解除」「个人辞职」「合同到期不续」。"))
    for role, why, fix in (
            ("signed", "没有「是否签书面合同」列，算不了二倍工资差额",
             "加一列「是否签书面合同」，填「是」或「否」。"),
            ("unsigned", "没有「未签合同月数」列，二倍工资按 0 算",
             "加一列「未签合同月数」，填实际未签的月数（最多 11）。"),
            ("ot_day", "没有加班小时列，加班费按 0 算",
             "要主张加班费的，加「平时加班小时」「周末加班小时」「法定节假日加班小时」三列；不要的留空。"),
            ("days", "没有年假列，未休年假按 0 算",
             "加「当年应休年假」「已休年假」两列，单位是天。"),
            ("cap", "没有「当地社平工资三倍」列，没法按三倍封顶",
             "加一列「当地社平工资三倍」，填当地上年度职工月平均工资 ×3；留空就按不封顶算。")):
        if role not in cols:
            out.append(("⚠", why, fix))
    return out


# ---------- 测算 ----------

def calc_one(p):
    r = {"p": p, "pending": [], "warns": [], "items": [], "sums": {}}
    if not p["name"]:
        r["pending"].append("没有姓名")
    if p["hire"] is None:
        r["pending"].append("入职日期认不出")
    if p["leave"] is None:
        r["pending"].append("离职日期认不出")
    if p["hire"] and p["leave"] and p["leave"] < p["hire"]:
        r["pending"].append("离职日期早于入职日期")
    if p["wage"] is None:
        r["pending"].append("工资待确认")
    elif p["wage"] <= 0:
        r["pending"].append("工资是 0 或负数")
    if p["kind"] is None:
        r["pending"].append("离职原因认不出")
    for k, lab in (("ot_day", "平时加班小时"), ("ot_weekend", "周末加班小时"),
                   ("ot_holiday", "法定节假日加班小时"), ("days", "应休年假"), ("used", "已休年假")):
        if p[k] is not None and p[k] < 0:
            r["pending"].append(f"{lab}是负数")
    if r["pending"]:
        r["status"] = "pending"
        return r
    r["status"] = "ok"

    wage = p["wage"]
    cap = p["cap"] if (p["cap"] and p["cap"] > 0) else None
    base = wage
    capped = False
    if cap and wage > cap:
        base, capped = cap, True
        r["warns"].append(f"月工资 {fmt_money(wage)} 高于当地社平三倍 {fmt_money(cap)}，"
                          f"补偿基数按 {fmt_money(cap)} 算，年限最多 12 年")

    mt, n_raw, n_text = service(p["hire"], p["leave"])
    n = min(n_raw, float(YEAR_CAP)) if capped else n_raw
    if capped and n_raw > YEAR_CAP:
        r["warns"].append(f"按工龄该给 {n_raw:g} 个月的经济补偿，超过高收入者 12 年封顶，按 12 个月算")

    r["mt"], r["n_raw"], r["n"], r["base"] = mt, n_raw, n, base
    r["items"].append(("在职年限", None, n_text,
                       "经济补偿按本单位工作年限：满 1 年算 1 个月，6 个月以上不满 1 年按 1 年，不满 6 个月按半个月"))

    kind = p["kind"]
    comp = notice = illegal = 0.0
    if kind == "illegal":
        illegal = 2 * base * n
        r["items"].append(("违法解除赔偿金（2N）", illegal,
                           f"{fmt_money(base)} × {n:g} × 2",
                           "《劳动合同法》第 87 条：违法解除按第 47 条经济补偿标准的二倍支付赔偿金"))
    else:
        if kind in ("negotiate", "expire", "notice40"):
            comp = base * n
            label = "终止劳动合同经济补偿金（N）" if kind == "expire" else "解除劳动合同经济补偿金（N）"
            r["items"].append((label, comp, f"{fmt_money(base)} × {n:g}",
                               "《劳动合同法》第 46 条、第 47 条"))
    if kind == "notice40":
        notice = wage
        r["items"].append(("代通知金（+1）", notice, f"{fmt_money(wage)} × 1",
                           "《劳动合同法》第 40 条：未提前 30 日书面通知，额外支付 1 个月工资"))
        r["warns"].append("代通知金按上周工资标准算，这里用 12 个月平均工资代替，差得多就按上月工资改")

    # 二倍工资差额
    double = 0.0
    signed = p["signed"]
    if signed is False:
        months = min(p["unsigned"] or 0, DOUBLE_MAX)
        if months > 0:
            double = wage * months
            r["items"].append(("未签书面合同二倍工资差额", double,
                               f"{fmt_money(wage)} × {months:g} 个月（最多 11 个月）",
                               "《劳动合同法》第 82 条第 1 款、实施条例第 6、7 条：自用工满 1 个月次日起至满 1 年前一日"))
        else:
            r["warns"].append("写着未签书面合同，但未签月数是 0，二倍工资差额按 0 算")
    r["double"] = double

    # 加班费
    hourly = wage / WAGE_DAYS / 8
    od, ow, oh = p["ot_day"] or 0, p["ot_weekend"] or 0, p["ot_holiday"] or 0
    pay_d, pay_w, pay_h = od * hourly * 1.5, ow * hourly * 2, oh * hourly * 3
    ot_total = pay_d + pay_w + pay_h
    if od > 0:
        r["items"].append(("加班费－平时（1.5 倍）", pay_d,
                           f"{fmt_money(wage)} ÷ 21.75 ÷ 8 × 1.5 × {od:g} 小时 = 时薪 {hourly:,.2f} 元",
                           "《劳动法》第 44 条第 1 项"))
    if ow > 0:
        r["items"].append(("加班费－休息日（2 倍）", pay_w,
                           f"{fmt_money(wage)} ÷ 21.75 ÷ 8 × 2 × {ow:g} 小时",
                           "《劳动法》第 44 条第 2 项：休息日加班又不能安排补休的，付 2 倍"))
    if oh > 0:
        r["items"].append(("加班费－法定节假日（3 倍）", pay_h,
                           f"{fmt_money(wage)} ÷ 21.75 ÷ 8 × 3 × {oh:g} 小时",
                           "《劳动法》第 44 条第 3 项：法定节假日加班付 3 倍，不能用补休代替"))
    if (od + ow + oh) > 0:
        span = min(max(1, mt), 12)
        if (od + ow + oh) / span > OT_CAP:
            r["warns"].append(f"加班合计 {od + ow + oh:g} 小时，按 {span} 个月摊每月 "
                              f"{(od + ow + oh) / span:.1f} 小时，超过每月 36 小时上限")
    r["ot"] = ot_total

    # 未休年假
    days = (p["days"] or 0) - (p["used"] or 0)
    if days < 0:
        days = 0.0
    daily = wage / WAGE_DAYS
    leave300 = daily * days * 3
    leave200 = daily * days * 2
    if days > 0:
        r["items"].append(("未休年假工资（300% 合计）", leave300,
                           f"{fmt_money(wage)} ÷ 21.75 × {days:g} 天 × 300%",
                           "《职工带薪年休假条例》第 5 条第 3 款、实施办法第 10 条：按日工资 300% 支付"))
        r["items"].append(("未休年假（其中应另付 200%）", leave200,
                           f"{fmt_money(wage)} ÷ 21.75 × {days:g} 天 × 200%",
                           "300% 里已含正常工资 100%，仲裁请求只主张另付的 200%"))
    r["leave_days"] = days
    r["leave300"], r["leave200"] = leave300, leave200

    r["comp"], r["notice"], r["illegal"] = comp, notice, illegal
    r["total"] = comp + notice + illegal + double + ot_total + leave200
    r["sums"] = {"comp": comp, "notice": notice, "illegal": illegal, "double": double,
                 "ot": ot_total, "leave": leave200}
    return r


def calc_all(persons):
    return [calc_one(p) for p in persons]


# ---------- Excel ----------

HEAD_FILL = "DCE6F1"


def style_head(ws, row, ncol):
    from openpyxl.styles import Alignment, Font, PatternFill
    for j in range(1, ncol + 1):
        c = ws.cell(row, j)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def write_measure_xlsx(out, results):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    ws = wb.active
    ws.title = "测算汇总"
    head = ["姓名", "岗位", "在职年限", "离职原因", "计发基数", "经济补偿 N", "代通知金",
            "赔偿金 2N", "二倍工资差额", "加班费", "未休年假 200%", "合计", "备注"]
    widths = [10, 12, 9, 18, 12, 12, 10, 12, 13, 12, 12, 13, 40]
    for j, h in enumerate(head, 1):
        ws.cell(1, j, h)
    style_head(ws, 1, len(head))
    ws.freeze_panes = "A2"

    def num(c, v):
        if v is None:
            c.value = None
        else:
            c.value = round(v, 2)
            c.number_format = "#,##0.00"

    r = 2
    totals = {k: 0.0 for k in ("comp", "notice", "illegal", "double", "ot", "leave", "total")}
    for res in results:
        p = res["p"]
        ws.cell(r, 1, p["name"] or "（无姓名）")
        ws.cell(r, 2, p["post"])
        if res["status"] != "ok":
            ws.cell(r, 3, "—")
            ws.cell(r, 4, REASON_LABEL.get(p["kind"], p["reason_raw"] or "—"))
            for j in range(5, 13):
                ws.cell(r, j, None)
            c = ws.cell(r, 13, "待确认：" + "、".join(res["pending"]))
            c.font = Font(color="C00000")
            for j in range(1, 14):
                ws.cell(r, j).fill = PatternFill("solid", fgColor="FFF2CC")
            r += 1
            continue
        mt = res["mt"]
        ws.cell(r, 3, f"{mt // 12} 年 {mt % 12} 个月")
        ws.cell(r, 4, REASON_LABEL.get(p["kind"], p["reason_raw"]))
        num(ws.cell(r, 5), res["base"])
        num(ws.cell(r, 6), res["comp"])
        num(ws.cell(r, 7), res["notice"])
        num(ws.cell(r, 8), res["illegal"])
        num(ws.cell(r, 9), res["double"])
        num(ws.cell(r, 10), res["ot"])
        num(ws.cell(r, 11), res["leave200"])
        num(ws.cell(r, 12), res["total"])
        note = "；".join(res["warns"])
        ws.cell(r, 13, note)
        for k, j in (("comp", 6), ("notice", 7), ("illegal", 8), ("double", 9),
                     ("ot", 10), ("leave", 11), ("total", 12)):
            totals[k] += res["sums"].get(k, 0) if k != "total" else res["total"]
        r += 1

    ws.cell(r, 1, "合计").font = Font(bold=True)
    for j in (1, 2, 3, 4):
        ws.cell(r, j).fill = PatternFill("solid", fgColor=HEAD_FILL)
    for k, j in (("comp", 6), ("notice", 7), ("illegal", 8), ("double", 9),
                 ("ot", 10), ("leave", 11), ("total", 12)):
        c = ws.cell(r, j)
        c.value = round(totals[k], 2)
        c.number_format = "#,##0.00"
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
    ws.cell(r, 13, "只合计「已测算」的人；黄色行是待确认，不参与合计").font = Font(size=9, color="808080")

    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    # 计算明细
    ws2 = wb.create_sheet("计算明细")
    head2 = ["姓名", "项目", "金额（元）", "计算式", "依据"]
    for j, h in enumerate(head2, 1):
        ws2.cell(1, j, h)
    style_head(ws2, 1, len(head2))
    ws2.freeze_panes = "A2"
    rr = 2
    for res in results:
        p = res["p"]
        if res["status"] != "ok":
            ws2.cell(rr, 1, p["name"] or "（无姓名）")
            ws2.cell(rr, 2, "未测算")
            ws2.cell(rr, 4, "、".join(res["pending"]))
            ws2.cell(rr, 5, "把这几项补齐再跑 compute")
            rr += 1
            continue
        for name, amount, formula, law in res["items"]:
            ws2.cell(rr, 1, p["name"])
            ws2.cell(rr, 2, name)
            if amount is not None:
                c = ws2.cell(rr, 3, round(amount, 2))
                c.number_format = "#,##0.00"
            ws2.cell(rr, 4, formula)
            ws2.cell(rr, 5, law)
            rr += 1
        ws2.cell(rr, 1, p["name"])
        ws2.cell(rr, 2, "合计").font = Font(bold=True)
        c = ws2.cell(rr, 3, round(res["total"], 2))
        c.number_format = "#,##0.00"
        c.font = Font(bold=True)
        ws2.cell(rr, 4, "各请求项相加")
        ws2.cell(rr, 5, "不含已含在工资里的年假 100% 部分")
        rr += 1
    for j, w in enumerate([10, 26, 14, 52, 56], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    # 口径说明
    ws3 = wb.create_sheet("口径说明")
    ws3["A1"] = "测算口径（改表里的数，结果会跟着变；这里的口径不会变）"
    ws3["A1"].font = Font(bold=True, size=12)
    rows = [
        ("月计薪天数", "21.75 天", "劳社部发〔2008〕3 号：日工资 = 月工资 ÷ 21.75，小时工资 = 日工资 ÷ 8"),
        ("经济补偿 N", "满 1 年 1 个月；6 个月以上不满 1 年按 1 年；不满 6 个月半个月", "《劳动合同法》第 47 条"),
        ("高收入封顶", "月工资高于当地社平三倍的，按三倍计，年限最多 12 年", "《劳动合同法》第 47 条第 2 款"),
        ("代通知金 +1", "第 40 条情形未提前 30 天书面通知，额外 1 个月工资", "《劳动合同法》第 40 条"),
        ("违法解除 2N", "按经济补偿标准的二倍", "《劳动合同法》第 87 条"),
        ("二倍工资差额", "自用工满 1 个月次日至满 1 年前一日，最多 11 个月，按实际工资算、不封顶",
         "《劳动合同法》第 82 条；实施条例第 6、7 条"),
        ("加班费", "平时 1.5 倍、休息日 2 倍、法定节假日 3 倍；每月加班一般不超 36 小时",
         "《劳动法》第 41、44 条"),
        ("未休年假", "按日工资 300% 支付，其中 100% 是正常工资，另需支付 200%", "《职工带薪年休假条例》第 5 条"),
        ("仲裁时效", "一般 1 年；劳动报酬争议在劳动关系存续期间不受 1 年限制，终止后 1 年内提出",
         "《劳动争议调解仲裁法》第 27 条"),
    ]
    ws3["A3"], ws3["B3"], ws3["C3"] = "项目", "口径", "依据"
    style_head(ws3, 3, 3)
    for i, (a, b, c) in enumerate(rows, 4):
        ws3.cell(i, 1, a)
        ws3.cell(i, 2, b)
        ws3.cell(i, 3, c)
        ws3.cell(i, 3).alignment = Alignment(wrap_text=True, vertical="top")
    for j, w in enumerate([16, 58, 62], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w
    note_row = 4 + len(rows) + 1
    ws3.cell(note_row, 1, "提醒").font = Font(bold=True)
    ws3.cell(note_row + 1, 1, DISCLAIM).alignment = Alignment(wrap_text=True, vertical="top")
    ws3.merge_cells(start_row=note_row + 1, start_column=1, end_row=note_row + 1, end_column=3)
    ws3.row_dimensions[note_row + 1].height = 60

    wb.save(str(out))


def write_evidence_xlsx(out, results, cols):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font
    from openpyxl.utils import get_column_letter

    good = [r for r in results if r["status"] == "ok"]
    ok = [r["p"] for r in good]
    pending = [r["p"] for r in results if r["status"] != "ok"]
    has_ot = [p["name"] for p in ok if (p["ot_day"] or 0) + (p["ot_weekend"] or 0) + (p["ot_holiday"] or 0) > 0]
    no_contract = [p["name"] for p in ok if p["signed"] is False]
    illegal = [p["name"] for p in ok if p["kind"] == "illegal"]
    leave = [r["p"]["name"] for r in good if (r["leave_days"] or 0) > 0]

    def who(names, default="所有人"):
        return "、".join(names) if names else default

    items = [
        ("劳动仲裁申请书（原件 + 副本）", "写明请求事项、事实和理由；份数按被申请人人数 +1 准备", "所有人"),
        ("申请人身份证复印件", "证明申请人主体资格", "所有人"),
        ("企业信用信息公示报告 / 营业执照", "证明被申请人主体资格（去市场监管部门网站打印）", "所有人"),
        ("劳动合同（各期）", "证明劳动关系、岗位、工资标准、合同期限", "所有人"),
        ("工资银行流水（近 12–24 个月）", "证明实际工资、发放时间，是算补偿基数和二倍工资的核心证据", "所有人"),
        ("工资条 / 工资表 / 个税申报记录", "证明工资构成（基本工资、奖金、津贴），拆清加班费基数", "所有人"),
        ("社保、公积金缴费记录", "证明劳动关系存续期间，补强工龄", "所有人"),
        ("考勤记录（打卡、排班表、钉钉/企业微信导出）", "证明出勤天数、加班事实；单位掌握考勤的，可要求单位举证",
         who(has_ot)),
        ("加班审批单 / 加班通知 / 工作群消息", "证明加班是单位安排、加了多少小时", who(has_ot)),
        ("解除（终止）劳动合同通知书", "证明解除主体、时间、写明的理由；没有书面通知对劳动者有利", "所有人"),
        ("离职证明 / 工作交接单", "证明离职时间和离职方式", "所有人"),
        ("入职登记表、招聘记录、录用通知", "证明入职时间；单位拿不出劳动合同的，可反证未签", who(no_contract, "所有人")),
        ("工牌、工服、门禁记录、工作邮件", "没有劳动合同时，证明事实劳动关系", who(no_contract, "所有人")),
        ("解除前后的录音、谈话记录", "证明单位是口头辞退、辞退理由不成立（录音要合法取得，别剪辑）", who(illegal)),
        ("公司规章制度、员工手册及签收记录", "单位以严重违纪为由解除时的抗辩证据；没有签收记录的对劳动者有利", "所有人"),
        ("年休假申请、审批记录、放假通知", "证明应休未休的天数", who(leave, "所有人")),
        ("当地上年度职工月平均工资公布文件", "证明社平三倍封顶线", "所有人"),
        ("证人证言（在职或离职同事）", "补强加班、辞退经过等口头事实；证人一般要出庭", "按需"),
    ]
    wb = Workbook()
    ws = wb.active
    ws.title = "证据清单"
    head = ["序号", "证据名称", "证明目的", "有无", "适用对象", "备注"]
    for j, h in enumerate(head, 1):
        ws.cell(1, j, h)
    style_head(ws, 1, len(head))
    ws.freeze_panes = "A2"
    for i, (name, purpose, target) in enumerate(items, 1):
        ws.cell(i + 1, 1, i)
        ws.cell(i + 1, 2, name)
        ws.cell(i + 1, 3, purpose)
        ws.cell(i + 1, 4, "")
        ws.cell(i + 1, 5, target)
        ws.cell(i + 1, 6, "")
        for j in (2, 3):
            ws.cell(i + 1, j).alignment = Alignment(wrap_text=True, vertical="top")
    for j, w in enumerate([6, 40, 56, 8, 22, 20], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    r = len(items) + 3
    ws.cell(r, 2, "「有无」一列自己填：有 / 没有 / 找单位要。没有的尽快补，找不到的想别的证据替代。").font = \
        Font(size=9, color="808080")
    ws.cell(r + 1, 2, "证据要原件或原始载体（手机里的聊天记录别只截屏，开庭带手机）。").font = \
        Font(size=9, color="808080")
    if pending:
        ws.cell(r + 2, 2, "还没测算的人：" + "、".join(p["name"] or f"第{p['row']}行" for p in pending)
                + "，证据先按「所有人」那几项准备。").font = Font(size=9, color="C00000")

    ws2 = wb.create_sheet("说明")
    ws2["A1"] = "证据怎么用"
    ws2["A1"].font = Font(bold=True, size=12)
    tips = [
        "先看「适用对象」：只给需要的人准备，别一股脑全交，交多了反而给对方送材料。",
        "工资、考勤这类由单位掌握的证据，劳动者拿不到的，可以在仲裁时申请仲裁委责令单位提供；"
        "单位不提供，一般会作出对单位不利的认定。",
        "二倍工资差额的关键是「没签书面合同」：单位拿不出你签字的合同，你又没有签收记录，主张更容易成立。",
        "加班费的关键是「单位安排」：光有打卡记录不够，最好有排班表、加班审批、工作群通知。",
        "违法解除的关键是「解除理由不成立」：书面通知、录音、证人，能把「谁提出的、什么理由」说清楚。",
        "证据按时间顺序编号，和仲裁请求一一对应；每份证据写一句「证明什么」，别让仲裁员自己猜。",
        "各地仲裁委对材料份数、格式要求不同，立案前打 12333 或去窗口问一次。",
    ]
    for i, t in enumerate(tips, 3):
        ws2.cell(i, 1, "· " + t).alignment = Alignment(wrap_text=True, vertical="top")
        ws2.merge_cells(start_row=i, start_column=1, end_row=i, end_column=2)
        ws2.row_dimensions[i].height = 34
    ws2.column_dimensions["A"].width = 100
    ws2.cell(len(tips) + 4, 1, DISCLAIM).font = Font(size=9, color="808080")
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


def requests_of(res):
    """把一个人的测算结果变成仲裁请求项：[(请求事项, 金额, 计算依据, 法律依据)]"""
    p = res["p"]
    out = []
    base = res["base"]
    n = res["n"]
    if res["illegal"] > 0:
        out.append(("请求裁决被申请人支付违法解除劳动合同赔偿金（2N）", res["illegal"],
                    f"月工资基数 {fmt_money(base)} 元 × 年限 {n:g} 年 × 2 = {fmt_money(res['illegal'])} 元；"
                    f"工作年限按在职 {res['mt'] // 12} 年 {res['mt'] % 12} 个月折算",
                    "《劳动合同法》第 47 条、第 87 条"))
    elif res["comp"] > 0:
        label = "终止" if p["kind"] == "expire" else "解除"
        out.append((f"请求裁决被申请人支付{label}劳动合同经济补偿金（N）", res["comp"],
                    f"月工资基数 {fmt_money(base)} 元 × 年限 {n:g} 年 = {fmt_money(res['comp'])} 元；"
                    f"工作年限按在职 {res['mt'] // 12} 年 {res['mt'] % 12} 个月折算",
                    "《劳动合同法》第 46 条、第 47 条"))
    if res["notice"] > 0:
        out.append(("请求裁决被申请人支付代通知金（未提前 30 日书面通知）", res["notice"],
                    f"{fmt_money(p['wage'])} 元 × 1 个月（按上月工资标准，这里用 12 个月平均工资代替）",
                    "《劳动合同法》第 40 条"))
    if res["double"] > 0:
        months = min(p["unsigned"] or 0, DOUBLE_MAX)
        out.append(("请求裁决被申请人支付未订立书面劳动合同的二倍工资差额", res["double"],
                    f"{fmt_money(p['wage'])} 元 × {months:g} 个月 = {fmt_money(res['double'])} 元；"
                    f"自用工满 1 个月的次日起算，最多 11 个月，按实际工资算、不受社平三倍封顶",
                    "《劳动合同法》第 82 条；实施条例第 6、7 条"))
    if res["ot"] > 0:
        parts = []
        if (p["ot_day"] or 0) > 0:
            parts.append(f"平时 {p['ot_day']:g} 小时 × 1.5")
        if (p["ot_weekend"] or 0) > 0:
            parts.append(f"休息日 {p['ot_weekend']:g} 小时 × 2")
        if (p["ot_holiday"] or 0) > 0:
            parts.append(f"法定节假日 {p['ot_holiday']:g} 小时 × 3")
        out.append(("请求裁决被申请人支付加班费", res["ot"],
                    "小时工资 = " + fmt_money(p["wage"]) + " ÷ 21.75 ÷ 8 = "
                    + f"{p['wage'] / WAGE_DAYS / 8:,.2f} 元；" + "；".join(parts)
                    + f"；合计 {fmt_money(res['ot'])} 元",
                    "《劳动法》第 44 条；《工资支付暂行规定》第 13 条"))
    if res["leave200"] > 0:
        out.append(("请求裁决被申请人支付未休年休假工资（另付 200% 部分）", res["leave200"],
                    f"日工资 {fmt_money(p['wage'] / WAGE_DAYS)} 元 × 未休 {res['leave_days']:g} 天 × 200%"
                    f" = {fmt_money(res['leave200'])} 元；300% 中已含正常工资 100%",
                    "《职工带薪年休假条例》第 5 条；实施办法第 10、11 条"))
    return out


def write_request_docx(out, results):
    ok = [r for r in results if r["status"] == "ok"]
    pending = [r for r in results if r["status"] != "ok"]
    total = sum(r["total"] for r in ok)
    d = Doc()
    d.p("劳动仲裁请求清单", 20, "黑体", True, center=True, after=2)
    d.p(f"共 {len(ok)} 人已测算　｜　请求金额合计 {fmt_money(total)} 元", 9.5,
        color=(110, 110, 110), center=True, after=10)

    d.h("一、基本信息（自己填）")
    d.table(["项目", "内容"], [
        ["申请人", "姓名：　　　　　　　　身份证号：　　　　　　　　联系电话："],
        ["被申请人", "单位名称：　　　　　　　　统一社会信用代码：　　　　　　　　地址："],
        ["法定代表人", "姓名、职务："],
        ["仲裁委员会", "　　　　市（区）劳动人事争议仲裁委员会"],
        ["请求金额合计", f"{fmt_money(total)} 元（以本清单明细为准）"],
        ["仲裁请求", "1. 请求裁决被申请人支付下列款项；2. 本案仲裁费用由被申请人承担。"],
    ], [3.4, 12.8], 9.5)
    d.hint("基本信息、单位全称按营业执照抄，写错一个字都可能被要求补正；份数按被申请人人数 +1 准备。")

    d.h("二、请求事项汇总")
    rows = []
    for i, r in enumerate(ok, 1):
        items = requests_of(r)
        rows.append([str(i), r["p"]["name"], r["p"]["post"] or "—",
                     REASON_LABEL.get(r["p"]["kind"], ""), str(len(items)), fmt_money(r["total"])])
    rows.append(["", "合计", "", "", str(sum(len(requests_of(r)) for r in ok)), fmt_money(total)])
    d.table(["序号", "姓名", "岗位", "离职原因", "请求项数", "金额（元）"], rows,
            [1.4, 3.0, 3.4, 4.4, 1.8, 3.8])

    d.h("三、逐人请求事项、金额和依据")
    for idx, r in enumerate(ok, 1):
        p = r["p"]
        d.p(f"{idx}. {p['name']}　{p['post'] or ''}", 11.5, "黑体", True, before=8, after=2)
        d.p(f"在职 {r['mt'] // 12} 年 {r['mt'] % 12} 个月（{p['hire'].isoformat()} 至 "
            f"{p['leave'].isoformat()}），离职原因：{REASON_LABEL.get(p['kind'], '')}，"
            f"月工资基数 {fmt_money(r['base'])} 元。", 10, after=3)
        rows = []
        for j, (title, amount, basis, law) in enumerate(requests_of(r), 1):
            rows.append([str(j), title, fmt_money(amount), basis, law])
        rows.append(["", "小计", fmt_money(r["total"]), "各项相加", ""])
        d.table(["序号", "请求事项", "金额（元）", "计算依据", "法律依据"], rows,
                [1.0, 3.8, 2.6, 5.2, 3.6], 8.5)
        if r["warns"]:
            for w in r["warns"]:
                d.hint("注意：" + w)

    if pending:
        d.h("四、还没测算的人")
        for r in pending:
            d.p(f"· {r['p']['name'] or ('第 ' + str(r['p']['row']) + ' 行')}：" + "、".join(r["pending"]),
                10, color=(192, 0, 0))
        d.hint("这几个人表里的数不全或有错，没算金额；补齐后重跑 compute，再生成一次清单。")

    d.h(("五" if pending else "四") + "、算之前请先核对这几项")
    for t in [
        "工资基数用离职前 12 个月的平均应发工资（税前，含奖金、津贴、加班费），不是基本工资，也不是到手工资。",
        "经济补偿的年限按本单位工作年限算，不是按社保缴费年限；中间断过又回来的，一般连续计算。",
        "月工资高于当地社平三倍的，基数按三倍封顶、年限最多 12 年；表里没填社平三倍就没封顶。",
        "协商一致写的是「公司提出」，如果是你自己提的，经济补偿为 0，应改成「个人辞职」。",
        "二倍工资差额最多 11 个月，且受 1 年仲裁时效限制，离职久了可能已经过时效。",
        "加班费按实际加班小时算，每月超过 36 小时的部分本身不合法，工时要拿考勤和审批佐证。",
        "未休年假按 300% 算，但其中 100% 已经随工资发了，请求只写另付的 200%。",
    ]:
        d.p("· " + t, 10, after=2)

    d.h(("六" if pending else "五") + "、提交前的动作")
    for t in [
        "对着《证据清单.xlsx》把证据凑齐，「有无」一栏填完，没有的想办法补。",
        "仲裁时效：一般 1 年，从知道权利被侵害之日起算；劳动报酬在劳动关系存续期间不受 1 年限制，"
        "离职后 1 年内要提出。",
        "立案材料：仲裁申请书（按人数 +1 份）、身份证复印件、证据清单和证据副本、单位主体信息。",
        "不确定管辖、材料格式，先打 12333 或去当地仲裁委窗口问，各地要求不一样。",
    ]:
        d.p("· " + t, 10, after=2)

    d.p()
    d.hint(DISCLAIM)
    d.save(out)


# ---------- 命令 ----------

def out_path(name, a):
    base = Path(a.out_dir).expanduser() if getattr(a, "out_dir", None) else Path(".")
    return hk.new_path(base / name)


def read_input(a, need_sheet=False):
    f = hk.need_file(a.file)
    if f.suffix.lower() not in (".xlsx", ".xlsm", ".xls"):
        raise hk.UserError("只认 .xlsx、.xlsm；老的 .xls 先用 Excel 或 WPS 另存为 .xlsx")
    if f.suffix.lower() == ".xls":
        raise hk.UserError("老的 .xls 打不开：用 Excel 或 WPS 打开，另存为 .xlsx 再跑")
    rows, sheet, hrow, cols = load(f, getattr(a, "sheet", None))
    return f, rows, sheet, hrow, cols


def collect(rows, hrow, cols):
    persons = []
    for rn in data_rows(rows, hrow):
        first = str(rows[rn][0] if rows[rn] else "").strip()
        if re.match(r"^(合\s*计|总\s*计|小\s*计|平均)", first):
            continue
        p = parse_person(rows, rn, cols)
        if not p["name"] and p["hire"] is None and p["wage"] is None:
            continue
        persons.append(p)
    return persons


def cmd_check(a):
    f, rows, sheet, hrow, cols = read_input(a)
    persons = collect(rows, hrow, cols)
    print(f"检查：{f.name}（sheet：{sheet}，表头第 {hrow + 1} 行，数据 {len(persons)} 人）")
    print("认出的列：" + ("　".join(f"{ROLE_NAME[r]}={rows[hrow][cols[r]]}" for r in ROLE_ORDER if r in cols)
                          or "一列都没认出来"))
    print()
    issues = list(table_issues(rows, hrow, cols))
    for p in persons:
        issues += validate(p)

    names = {}
    for p in persons:
        if p["name"]:
            names[p["name"]] = names.get(p["name"], 0) + 1
    dup = [n for n, c in names.items() if c > 1]
    if dup:
        issues.append(("⚠", "重名：" + "、".join(dup),
                       "同名的加区分（如「张伟（生产）」「张伟（销售）」），否则清单和证据会对错人。"))
    if not persons:
        issues.append(("✘", "表里一个人都没读到",
                       "表头下面从第一行起一人一行，姓名那列不能空；有合并单元格的先拆开。"))

    seen = {}
    for p in persons:
        key = (p["name"], p["hire_raw"], p["leave_raw"], p["wage_raw"])
        if p["name"] and key in seen:
            issues.append(("✘", f"第 {p['row']} 行和第 {seen[key]} 行像是同一个人（姓名、日期、工资都一样）",
                           "多半是复制粘贴了两遍：删掉重复的那行，否则每个人的金额都会被算两次。"))
        else:
            seen[key] = p["row"]

    for lv, title, fix in issues:
        print(f"{lv} {title}")
        print(f"   怎么改：{fix}\n")
    if not issues:
        print("✔ 没查出问题，可以直接 compute。")
    else:
        n_bad = sum(1 for x in issues if x[0] == "✘")
        tail = f"共 {len(issues)} 条：✘ {n_bad} 条必须先改，其余留意。" if n_bad else \
            f"共 {len(issues)} 条，都是提醒，可以直接 compute。"
        print(tail + f"改完再跑：compute {f.name}")
    return 0


def cmd_compute(a):
    f, rows, sheet, hrow, cols = read_input(a)
    persons = collect(rows, hrow, cols)
    if not persons:
        raise hk.UserError("表里一个人都没读到：表头下面一人一行，姓名不能空")
    results = calc_all(persons)
    ok = [r for r in results if r["status"] == "ok"]
    pending = [r for r in results if r["status"] != "ok"]
    if not ok:
        raise hk.UserError("所有人都有问题，一个都没法算：先跑 check 看看怎么改（"
                           + "；".join(f"{r['p']['name'] or '第' + str(r['p']['row']) + '行'}："
                                      + "、".join(r["pending"]) for r in pending[:3]) + "）")

    print(f"读到：{f.name}（sheet：{sheet}，表头第 {hrow + 1} 行，{len(persons)} 人）")
    print(f"认出的列：{'　'.join(f'{ROLE_NAME[r]}={rows[hrow][cols[r]]}' for r in ROLE_ORDER if r in cols)}")
    print()
    head = ["姓名", "离职原因", "年限", "基数", "补偿N", "代通知", "赔偿2N", "二倍工资", "加班费",
            "年假200%", "合计"]
    body = []
    for r in ok:
        body.append([r["p"]["name"], REASON_LABEL.get(r["p"]["kind"], ""),
                     f"{r['n']:g}", fmt_money(r["base"]), fmt_money(r["comp"]), fmt_money(r["notice"]),
                     fmt_money(r["illegal"]), fmt_money(r["double"]), fmt_money(r["ot"]),
                     fmt_money(r["leave200"]), fmt_money(r["total"])])
    print_table(head, body)
    total = sum(r["total"] for r in ok)
    print(f"\n合计：{fmt_money(total)} 元（{len(ok)} 人已测算"
          + (f"，{len(pending)} 人待确认" if pending else "") + "）")

    if pending:
        print("\n== 待确认（没算，不瞎猜）==")
        for r in pending:
            print(f"· {r['p']['name'] or ('第 ' + str(r['p']['row']) + ' 行')}：" + "、".join(r["pending"]))
        print("  补齐后重跑 compute 就会算进去。")

    warns = [(r["p"]["name"], w) for r in ok for w in r["warns"]]
    if warns:
        print("\n== 要注意 ==")
        for name, w in warns:
            print(f"· {name}：{w}")

    xlsx_out = out_path("劳动争议测算.xlsx", a)
    docx_out = out_path("仲裁请求清单.docx", a)
    ev_out = out_path("证据清单.xlsx", a)
    write_measure_xlsx(xlsx_out, results)
    write_request_docx(docx_out, results)
    write_evidence_xlsx(ev_out, results, cols)

    print("\n已出：")
    print(f"  {xlsx_out}（每人分项 + 合计、计算明细、口径说明）")
    print(f"  {docx_out}（请求事项、金额、计算依据、法律条文）")
    print(f"  {ev_out}（证据名称、证明目的、有无）")
    print("\n下一步：先跑 check 把 ✘ 改掉再重算；证据按清单凑齐；")
    print("要把测算做成给领导、律师看的汇报 PPT，交给 hopkit-report-ppt。")
    print("\n" + DISCLAIM)
    return 0


SAMPLE = [
    ("张伟", "生产主管", date(2019, 3, 1), date(2025, 9, 30), 15000, 34000, "是", 0, 0, 0, 0, 10, 6,
     "协商一致"),
    ("李静", "销售经理", date(2016, 7, 1), date(2025, 11, 15), 42000, 33000, "是", 0, 0, 0, 0, 8, 8,
     "公司违法解除"),
    ("王强", "仓库管理员", date(2024, 6, 1), date(2025, 8, 31), 8000, 28000, "否", 14, 0, 0, 0, 5, 0,
     "个人辞职"),
    ("赵敏", "客服专员", date(2020, 2, 10), date(2025, 10, 31), 12000, 30000, "是", 0, 260, 180, 30, 10, 3,
     "合同到期不续"),
    ("孙磊", "技术总监", date(2010, 5, 1), date(2025, 6, 30), 50000, 30000, "是", 0, 0, 0, 0, 15, 15,
     "合同到期不续"),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    out = out_path("员工情况.xlsx", a)
    wb = Workbook()
    ws = wb.active
    ws.title = "员工情况"
    ws["A1"] = "示例员工情况表（数字是编的，只用来试 check / compute；一人一行）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["姓名", "岗位", "入职日期", "离职日期", "离职前12个月平均工资", "当地社平工资三倍",
            "是否签书面合同", "未签合同月数", "平时加班小时", "周末加班小时", "法定节假日加班小时",
            "当年应休年假", "已休年假", "离职原因"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    for i, row in enumerate(SAMPLE, 3):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            if isinstance(v, date):
                c.number_format = "yyyy-mm-dd"
            elif j in (5, 6, 8, 9, 10, 11, 12, 13):
                c.number_format = "#,##0"
    for j, w in enumerate([10, 12, 12, 12, 20, 18, 14, 12, 12, 12, 16, 12, 10, 20], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.row_dimensions[2].height = 32
    ws.freeze_panes = "A3"
    wb.save(str(out))
    print(f"已存：{out}（5 人，覆盖 5 种情形）")
    print("  · 张伟：协商一致解除，工龄刚好 6 年 6 个月（试「6 个月以上按 1 年」）")
    print("  · 李静：公司违法解除，工资高于社平三倍（试 2N + 三倍封顶）")
    print("  · 王强：没签书面合同、未签 14 个月（试二倍工资最多 11 个月），个人辞职无补偿")
    print("  · 赵敏：平时 260 / 周末 180 / 法定节假日 30 小时，未休年假 7 天（试加班费和 36 小时提示）")
    print("  · 孙磊：工龄 15 年、工资超三倍（试经济补偿年限 12 年封顶）")
    print("\n接着跑：check 员工情况.xlsx　→　compute 员工情况.xlsx")
    print("想试「待确认」：把某人的工资清空再跑 compute，那行会标成待确认、不进合计。")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读员工情况表、能写测算表和证据清单")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '?')}：能写仲裁请求清单")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    print("这个技能在本机运行：不联网、不用 Key、不上传员工数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="lc.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("check", help="校验表头和取值：缺列、日期倒挂、工资为 0、负加班、负年假")
    c.add_argument("file")
    c.add_argument("--sheet", help="Excel 里第几张表")
    c = s.add_parser("compute", help="测算补偿金、赔偿金、二倍工资、加班费、未休年假，出 3 个文件")
    c.add_argument("file")
    c.add_argument("--sheet")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("sample", help="造一份 5 人的示例员工情况表")
    c.add_argument("--out", help="存到哪个文件（默认当前目录的 员工情况.xlsx）")
    c.add_argument("--out-dir", help=argparse.SUPPRESS)
    return hk.run(p, {"check": cmd_check, "compute": cmd_compute, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
