"""客诉处理台账：读客诉记录（客户、产品、问题描述、严重度、受理时间、责任部门、处理状态、
回复时间、关闭时间、客户回访结果、8D 步骤完成情况），算受理到回复、回复到关闭的时长和超时项
（按严重度设时限），按产品、问题类型、责任部门分布，算 8D 步骤完成度，标同客户同产品窗口期内
的重复客诉（复发）；出客诉台账 Excel、8D 报告 Word 和复发预警。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import re
import sys
import unicodedata
from datetime import date, datetime, time, timedelta
from pathlib import Path

import hk_route as hk

DISCLAIM = ("台账只按表里的时间和勾选算：时限、超时、复发窗口都是管理口径，具体以公司客诉管理办法、"
            "与客户约定的服务条款为准；超时和复发是提醒，不直接用于考核或索赔。")

DEFAULT_SLA = {"重大": 24.0, "严重": 48.0, "一般": 72.0}   # 受理到首次回复的小时数
RECUR_DAYS = 90      # 复发窗口（天）
RECUR_N = 2          # 窗口内出现几次算复发

SEV_ORDER = ("重大", "严重", "一般")

D_NAMES = {
    1: "D1 成立小组", 2: "D2 描述问题", 3: "D3 临时措施", 4: "D4 根本原因",
    5: "D5 纠正措施", 6: "D6 实施验证", 7: "D7 预防再发", 8: "D8 小组总结",
}
D_REQ = {
    1: "成立跨部门小组，定组长、成员和分工",
    2: "描述问题：客户、产品、批次、数量、现象、发生和发现时间",
    3: "临时措施：在库、在途、在制、客户处同批产品先围堵",
    4: "根本原因：人机料法环测逐项排查，用数据或复现验证",
    5: "纠正措施：针对根因的永久对策，定责任人和完成日",
    6: "实施验证：小批试产或首批交付，确认不良率和客户认可",
    7: "预防再发：更新作业指导书、检验标准、FMEA，培训到岗",
    8: "小组总结：关闭客诉、归档，横向展开到同类产品和产线",
}

ALIASES = {
    "cid": ("客诉编号", "客诉单号", "投诉编号", "客诉号", "工单号", "单号", "编号"),
    "cust": ("客户", "客户名称", "客户简称", "客户名", "投诉客户", "客户单位"),
    "prod": ("产品", "产品名称", "品名", "产品型号", "型号", "物料", "物料名称"),
    "issue": ("问题描述", "客诉内容", "投诉内容", "不良描述", "投诉描述", "问题现象",
              "问题", "描述", "现象"),
    "type": ("问题类型", "客诉类型", "投诉类型", "问题类别", "分类", "类别"),
    "sev": ("严重度", "严重程度", "客诉等级", "严重级别", "等级", "级别"),
    "accept": ("受理时间", "受理日期", "接收时间", "投诉时间", "客诉时间", "登记时间", "发生时间"),
    "dept": ("责任部门", "责任单位", "处理部门", "归属部门", "部门"),
    "owner": ("责任人", "负责人", "处理人", "跟进人", "担当"),
    "status": ("处理状态", "客诉状态", "处理进度", "进度", "状态"),
    "reply": ("回复时间", "回复日期", "答复时间", "首次回复时间", "反馈时间", "响应时间"),
    "close": ("关闭时间", "关闭日期", "结案时间", "完结时间", "完成时间"),
    "follow": ("客户回访结果", "回访结果", "回访情况", "客户满意度", "满意度", "回访"),
    "d8": ("8d步骤", "8d完成情况", "8d进展", "8d进度", "8d报告", "8d"),
    "note": ("备注", "说明", "情况说明", "原因"),
}

ROLE_ORDER = ["cid", "cust", "prod", "issue", "type", "sev", "accept", "dept", "owner",
              "status", "reply", "close", "follow", "d8", "note"]

ROLE_NAME = {
    "cid": "客诉编号", "cust": "客户", "prod": "产品", "issue": "问题描述", "type": "问题类型",
    "sev": "严重度", "accept": "受理时间", "dept": "责任部门", "owner": "责任人",
    "status": "处理状态", "reply": "回复时间", "close": "关闭时间", "follow": "客户回访结果",
    "d8": "8D 步骤", "note": "备注",
}

EXCLUDE = ("合计", "小计", "总计", "备注", "说明", "序号")

SEV_MAP = {
    "一般": ("一般", "普通", "轻微", "低", "低级", "c", "三级", "3级", "一般客诉"),
    "严重": ("严重", "较重", "中", "中级", "b", "二级", "2级", "严重客诉"),
    "重大": ("重大", "特重", "特别严重", "紧急", "高", "高级", "a", "一级", "1级",
             "重大客诉", "致命", "高优"),
}

ST_UNHANDLED = ("未处理", "待处理", "新受理", "新建", "待分派", "未开始", "待受理", "未回复")
ST_INPROG = ("处理中", "跟进中", "进行中", "在办", "已分派", "处理", "跟进")
ST_REPLIED = ("已回复", "已答复", "已回应", "已响应", "待确认", "待回访")
ST_CLOSED = ("已关闭", "已结案", "关闭", "结案", "完结", "已完结", "完成", "已完成", "已办结", "办结")

FU_OK = ("满意", "很满意", "基本满意", "认可")
FU_BAD = ("不满意", "不太满意", "一般", "差", "不认可", "抱怨")
FU_NONE = ("未回访", "待回访", "未联系", "没回访", "未联系上", "未评价")

TYPE_RULES = [
    ("物流交期", ("物流", "运输", "到货", "交期", "延误", "发错", "少发", "多发", "漏发",
                  "快递", "发货", "缺货", "晚到")),
    ("单据资料", ("发票", "单据", "对账", "合同", "资料", "证书", "报告", "合格证",
                  "说明书", "认证", "图纸", "标识文件")),
    ("包装标识", ("包装", "标识", "标签", "唛头", "外箱", "破损", "铭牌", "条码")),
    ("尺寸规格", ("尺寸", "规格", "公差", "型号不符", "装不上", "偏大", "偏小", "厚度",
                  "长度", "直径", "孔距")),
    ("服务响应", ("态度", "响应", "沟通", "售后", "服务", "没人", "不回", "推诿",
                  "承诺", "电话", "拒修", "保修")),
    ("质量缺陷", ("不良", "故障", "损坏", "失效", "短路", "漏", "裂", "断", "变形", "色差",
                  "生锈", "异味", "杂质", "不工作", "烧", "噪", "精度", "性能", "跳闸",
                  "发热", "电压", "电流", "质量", "坏了")),
]

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
TIME_RE = re.compile(r"(?<!\d)(?P<h>\d{1,2})\s*[:：时点]\s*(?P<mi>\d{2})(?:\s*[:：分]\s*(?P<s>\d{2}))?"
                     r"|(?<!\d)(?P<h2>\d{1,2})\s*点\s*(?P<mi2>\d{1,2})?\s*分?")

EXCEL_EPOCH = date(1899, 12, 30)


# ---------- 表头 ----------

def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def detect_columns(headers):
    """先精确匹配，再按最长别名匹配，避免「客户回访结果」被「客户」抢走"""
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


def detect_d_cols(headers, used):
    """D1–D8 勾选列：表头写 D1 / 第1步 / 8D-D1 / D1 成立小组 都认"""
    out = {}
    for i, h in enumerate(headers):
        if i in used:
            continue
        s = norm(h)
        if not s:
            continue
        m = re.match(r"^(?:8d)?[-_ ]?d([1-8])(?!\d)", s) or re.match(r"^第?([1-8])步", s)
        if m:
            k = int(m.group(1))
            if k not in out:
                out[k] = i
    return out


def find_header(rows):
    best = (-1, None, {}, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r)
        dcols = detect_d_cols(r, set(cols.values()))
        score = (len(cols) + (3 if "cust" in cols else 0) + (2 if "accept" in cols else 0)
                 + (1 if "prod" in cols else 0) + (1 if dcols else 0))
        if score > best[0]:
            best = (score, i, cols, dcols)
    return best[1], best[2], best[3]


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
            hrow, cols, dcols = find_header(rows)
            score = (len(cols) + (3 if "cust" in cols else 0) + (2 if "accept" in cols else 0)
                     + (1 if "prod" in cols else 0) + (1 if dcols else 0))
            if best is None or score > best[0]:
                best = (score, name, rows)
        if best is None:
            raise hk.UserError("这个 Excel 是空的")
        return best[2], best[1]
    finally:
        wb.close()


# ---------- 日期时间 ----------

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


def parse_dt(v):
    """认时间：datetime、Excel 日期序列号（带小数=时刻）、2026-12-05 10:00、2026/12/5 9:30、
    2026年12月5日 10点30分；只有日期没有时刻的按 00:00 算"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, datetime):
        return v
    if isinstance(v, date):
        return datetime.combine(v, time(0, 0))
    if isinstance(v, (int, float)):
        x = float(v)
        if 19000101 <= int(x) <= 21001231 and x == int(x):
            try:
                return datetime(int(x) // 10000, int(x) // 100 % 100, int(x) % 100)
            except ValueError:
                return None
        if 20000 <= x <= 80000:
            base = datetime(1899, 12, 30)
            return base + timedelta(days=x)
        return None
    s = str(v).strip().replace("　", " ")
    d = parse_date(s)
    if d is None:
        return None
    m = TIME_RE.search(s)
    hh = mi = ss = 0
    if m:
        hh = int(m.group("h") or m.group("h2") or 0)
        mi = int(m.group("mi") or m.group("mi2") or 0)
        ss = int(m.group("s") or 0)
        if hh > 23 or mi > 59 or ss > 59:
            hh = mi = ss = 0
    return datetime.combine(d, time(hh, mi, ss))


def fmt_dt(x):
    if x is None:
        return ""
    if x.hour == 0 and x.minute == 0 and x.second == 0:
        return x.strftime("%Y-%m-%d")
    return x.strftime("%Y-%m-%d %H:%M")


def fmt_h(x):
    return "" if x is None else f"{x:.1f}"


def hours_between(a, b):
    if a is None or b is None:
        return None
    return (b - a).total_seconds() / 3600.0


# ---------- 归类 ----------

def sev_norm(s):
    t = norm(s)
    if not t:
        return ""
    for k, al in SEV_MAP.items():
        if t in al:
            return k
    return ""


def status_norm(s):
    t = norm(s)
    if not t:
        return ""
    if t in ST_CLOSED:
        return "已关闭"
    if t in ST_REPLIED:
        return "已回复"
    if t in ST_INPROG:
        return "处理中"
    if t in ST_UNHANDLED:
        return "未处理"
    return ""


def follow_norm(s):
    t = norm(s)
    if not t:
        return ""
    if t in FU_OK:
        return "满意"
    if t in FU_BAD:
        return "不满意"
    if t in FU_NONE:
        return "未回访"
    return ""


def classify_type(text):
    t = str(text or "")
    best, hit = "其他", 0
    for name, kws in TYPE_RULES:
        sc = sum(len(k) for k in kws if k in t)
        if sc > hit:
            best, hit = name, sc
    return best


def truthy(v):
    if v is None or isinstance(v, bool):
        return bool(v)
    if isinstance(v, (int, float)):
        return v != 0
    t = norm(v)
    if not t:
        return False
    return t in ("是", "有", "已", "完成", "已完", "已做", "y", "yes", "true", "√", "✓", "✔",
                 "●", "1", "已勾", "勾", "x", "done")


def parse_8d_text(s):
    """「D1、D2、D3-D5」「已做 D1D2」「1,2,3」都认"""
    t = str(s or "").upper().replace("－", "-").replace("—", "-").replace("~", "-")
    got = set()
    for m in re.finditer(r"D\s*([1-8])\s*[-至到]\s*D?\s*([1-8])(?!\d)", t):
        a, b = int(m.group(1)), int(m.group(2))
        got.update(range(min(a, b), max(a, b) + 1))
    for m in re.finditer(r"D\s*([1-8])(?!\d)", t):
        got.add(int(m.group(1)))
    if not got and re.fullmatch(r"[\s,，、;；/]*[1-8][\s,，、;；/1-8]*", t or "x"):
        got.update(int(c) for c in re.findall(r"[1-8]", t))
    return got


# ---------- 解析与计算 ----------

DT_FIELDS = {"accept": "受理时间", "reply": "回复时间", "close": "关闭时间"}


def parse_rows(rows, hrow, cols, dcols):
    out = []
    seq = 0
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        cust = str(g("cust") or "").strip()
        if cust in ("合计", "小计", "总计") or cust.startswith("合计"):
            continue
        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        seq += 1
        rec = {"row": i + 1, "seq": seq, "bad": []}
        rec["cid"] = str(g("cid") or "").strip() or f"C{seq:03d}"
        rec["cust"] = cust
        rec["prod"] = str(g("prod") or "").strip()
        rec["issue"] = str(g("issue") or "").strip()
        rec["dept"] = str(g("dept") or "").strip()
        rec["owner"] = str(g("owner") or "").strip()
        rec["note"] = str(g("note") or "").strip()
        rec["sev_raw"] = str(g("sev") or "").strip()
        rec["sev"] = sev_norm(rec["sev_raw"])
        rec["status_raw"] = str(g("status") or "").strip()
        rec["status"] = status_norm(rec["status_raw"])
        rec["follow_raw"] = str(g("follow") or "").strip()
        rec["follow"] = follow_norm(rec["follow_raw"])
        rec["type"] = str(g("type") or "").strip() or classify_type(rec["issue"])

        for role, label in DT_FIELDS.items():
            v = g(role)
            rec[role] = parse_dt(v)
            raw = str(v if v is not None else "").strip()
            if raw and rec[role] is None:
                rec["bad"].append((role, raw))

        d = {k: None for k in range(1, 9)}
        for k, j in dcols.items():
            v = row[j] if j < len(row) else None
            raw = str(v if v is not None else "").strip()
            d[k] = truthy(v) if raw else False
        text8 = str(g("d8") or "").strip()
        if text8:
            got = parse_8d_text(text8)
            for k in got:
                d[k] = True
            if not dcols:
                for k in range(1, 9):
                    if d[k] is None:
                        d[k] = False
        rec["d"] = d
        rec["d_has_cols"] = bool(dcols) or bool(text8)
        out.append(rec)
    return out


def enrich(rec, today, sla):
    d = dict(rec)
    acc, rep, clo = rec["accept"], rec["reply"], rec["close"]
    d["reply_h"] = hours_between(acc, rep)
    d["close_h"] = hours_between(rep, clo)
    d["total_h"] = hours_between(acc, clo)
    d["sla_h"] = sla.get(rec["sev"]) if rec["sev"] else None
    base_now = datetime.combine(today, time(23, 59, 59))

    st = rec["status"]
    if acc is None or d["sla_h"] is None:
        d["verdict"], d["over_h"] = "未判定", None
    elif rep is not None:
        over = d["reply_h"] - d["sla_h"]
        d["over_h"] = over
        d["verdict"] = "超时" if over > 0 else "未超时"
    elif st == "已回复" or st == "已关闭":
        d["verdict"], d["over_h"] = "缺回复时间", None
    else:
        over = hours_between(acc, base_now) - d["sla_h"]
        d["over_h"] = over
        d["verdict"] = "超时（未回复）" if over > 0 else "计时中"

    done = [k for k in range(1, 9) if rec["d"].get(k)]
    d["d_done"] = done
    d["d_n"] = len(done)
    d["d_missing"] = [k for k in range(1, 9) if k not in done]
    d["needs_8d"] = rec["sev"] == "重大" or bool(done)

    flags = []
    if d["verdict"].startswith("超时"):
        flags.append("超时")
    if rec["sev"] == "重大":
        flags.append("重大")
    if rec["status"] == "已关闭" and rec["follow"] in ("", "未回访"):
        flags.append("待回访")
    if d["needs_8d"] and d["d_has_cols"] and d["d_n"] < 8:
        flags.append(f"8D 缺 {8 - d['d_n']} 步")
    d["flags"] = flags
    return d


def mark_recurrence(items, recur_days, recur_n):
    """同客户 + 同产品，窗口期内出现 recur_n 次及以上算复发；只标落在窗口里的那几条"""
    by = {}
    for d in items:
        if d["cust"] and d["prod"] and d["accept"]:
            by.setdefault((d["cust"], d["prod"]), []).append(d)
    groups = []
    for (cust, prod), lst in sorted(by.items(), key=lambda kv: kv[0]):
        lst.sort(key=lambda x: x["accept"])
        marked = set()
        for i in range(len(lst)):
            win = [j for j in range(i, len(lst))
                   if (lst[j]["accept"] - lst[i]["accept"]).days <= recur_days]
            if len(win) >= recur_n:
                marked.update(win)
        if not marked:
            continue
        picked = [lst[j] for j in sorted(marked)]
        gaps = [(picked[k + 1]["accept"] - picked[k]["accept"]).days for k in range(len(picked) - 1)]
        gid = len(groups) + 1
        groups.append({
            "gid": gid, "cust": cust, "prod": prod, "items": picked,
            "times": len(picked), "first": picked[0]["accept"], "last": picked[-1]["accept"],
            "min_gap": min(gaps) if gaps else 0,
        })
        for nth, it in enumerate(picked, 1):
            it["recur"] = gid
            it["recur_nth"] = nth
    for d in items:
        d.setdefault("recur", 0)
        d.setdefault("recur_nth", 0)
    return groups


def validate(items, cols, today):
    prob = []

    def add(lv, d, what, fix):
        prob.append((lv, d["cid"], d["row"], what, fix))

    seen = {}
    for d in items:
        seen.setdefault(d["cid"], []).append(d)

    for d in items:
        for role, raw in d["bad"]:
            add("✘", d, f"「{DT_FIELDS[role]}」认不出：{raw}",
                "写成 2026-12-05 10:00 这样（日期 + 时间）；只写「12月5日」认不出，要补年份；"
                "没有这一项的就把格子清空，别写「无」「待定」")
        if not d["cust"]:
            add("✘", d, "缺客户", "每一行都要写客户名称：按客户统计和复发判断都靠它")
        if not d["prod"]:
            add("✘", d, "缺产品", "每一行都要写产品：按产品统计和复发判断都靠它")
        if not d["sev"]:
            if d["sev_raw"]:
                add("✘", d, f"严重度写的是「{d['sev_raw']}」，认不出",
                    "严重度只能写：一般、严重、重大；时限按这三档设，写别的就没有回复时限")
            else:
                add("⚠", d, "严重度空着", "补上严重度（一般/严重/重大），否则超时判不了")
        if not d["status"]:
            if d["status_raw"]:
                add("✘", d, f"处理状态写的是「{d['status_raw']}」，认不出",
                    "状态只能写：未处理、处理中、已回复、已关闭；「处理完了」这种写法认不出，"
                    "改成「已关闭」或「处理中」")
            else:
                add("⚠", d, "处理状态空着", "补上状态：未处理 / 处理中 / 已回复 / 已关闭")
        if len(seen.get(d["cid"], [])) > 1:
            rows = "、".join(str(x["row"]) for x in seen[d["cid"]])
            add("✘", d, f"客诉编号「{d['cid']}」重复（第 {rows} 行）",
                "一条客诉一个编号：把重复的改成新编号；确实是同一条的，合并成一行再跑")
        acc, rep, clo = d["accept"], d["reply"], d["close"]
        if acc and rep and rep < acc:
            add("✘", d, f"回复时间 {fmt_dt(rep)} 早于受理时间 {fmt_dt(acc)}",
                "时间倒挂了：多半是把日期写错（比如回复写了去年）；改对之后超时才算得准")
        if rep and clo and clo < rep:
            add("✘", d, f"关闭时间 {fmt_dt(clo)} 早于回复时间 {fmt_dt(rep)}",
                "改成正确的关闭时间；确实还没关闭的，把关闭时间清空")
        if acc and clo and clo < acc:
            add("✘", d, f"关闭时间 {fmt_dt(clo)} 早于受理时间 {fmt_dt(acc)}",
                "检查年份和月份；关闭时间必须晚于受理时间")
        if acc and acc.date() > today:
            add("⚠", d, f"受理时间 {fmt_dt(acc)} 在基准日之后",
                "确认年份写错没有；还没发生的不该出现在台账里")
        if d["status"] in ("已回复", "已关闭") and rep is None:
            add("⚠", d, f"状态是「{d['status']}」，但没有回复时间",
                "补上首次回复时间，或者把状态改回「处理中」")
        if d["status"] == "已关闭" and clo is None:
            add("⚠", d, "状态是「已关闭」，但没有关闭时间", "补上关闭时间，关闭时长才算得出来")
        if acc and rep and d["status"] in ("未处理", "处理中"):
            add("⚠", d, f"状态是「{d['status']}」，但已经填了回复时间 {fmt_dt(rep)}",
                "有回复时间的状态至少是「已回复」；把状态改过来")
        if d["follow_raw"] and not d["follow"]:
            add("⚠", d, f"回访结果写的是「{d['follow_raw']}」，认不出",
                "回访结果只能写：满意、不满意、未回访")
        if d["status"] == "已关闭" and not d["follow_raw"]:
            add("·", d, "已关闭，但没填回访结果", "关闭后 3 天内回访：满意 / 不满意 / 未回访")
        if d["needs_8d"] and not d["d_has_cols"]:
            add("·", d, "重大客诉，表里没有 8D 步骤列",
                "加上 D1–D8 八列（勾选）或一列「8D 步骤」写 D1、D2、D3，8D 报告才有内容")
        elif d["needs_8d"] and d["d_n"] < 8:
            miss = "、".join(f"D{k}" for k in d["d_missing"])
            add("·", d, f"8D 还缺 {len(d['d_missing'])} 步：{miss}",
                "按 8D 步骤逐项关闭：原因没验证（D4）就急着上措施（D5），同样的客诉还会再来")
        if acc and d["status"] != "已关闭" and (today - acc.date()).days > 30:
            add("⚠", d, f"受理后 {(today - acc.date()).days} 天还没关闭",
                "确认卡在哪一步：给责任部门定完成日；长期挂着的客诉客户会再投诉一次")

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
    widths = [max([dw(h)] + [dw(r[i]) for r in rows]) for i, h in enumerate(head)]
    print("  ".join(pad(h, widths[i]) for i, h in enumerate(head)))
    print("  ".join("-" * w for w in widths))
    for r in rows:
        print("  ".join(pad(v, widths[i], right=(i > 0 and re.fullmatch(r"-?[\d,.]+", str(v))))
                       for i, v in enumerate(r)))


# ---------- Excel ----------

def ledger_xlsx(out, items, groups, today, sla, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    grey = PatternFill("solid", fgColor="EDEDED")

    wb = Workbook()
    total = len(items)
    by_sev = {k: sum(1 for d in items if d["sev"] == k) for k in SEV_ORDER}
    unknown_sev = sum(1 for d in items if not d["sev"])
    timeout = [d for d in items if d["verdict"].startswith("超时")]
    closed = [d for d in items if d["status"] == "已关闭"]
    rep_h = [d["reply_h"] for d in items if d["reply_h"] is not None and d["reply_h"] >= 0]
    clo_h = [d["close_h"] for d in items if d["close_h"] is not None and d["close_h"] >= 0]
    need8 = [d for d in items if d["needs_8d"] and d["d_has_cols"]]
    d_rate = (sum(d["d_n"] for d in need8) / (8 * len(need8))) if need8 else None

    def stat(rows):
        n = len(rows)
        to = sum(1 for d in rows if d["verdict"].startswith("超时"))
        rh = [d["reply_h"] for d in rows if d["reply_h"] is not None and d["reply_h"] >= 0]
        ch = [d["close_h"] for d in rows if d["close_h"] is not None and d["close_h"] >= 0]
        cl = sum(1 for d in rows if d["status"] == "已关闭")
        r8 = [d for d in rows if d["needs_8d"] and d["d_has_cols"]]
        dr = (sum(d["d_n"] for d in r8) / (8 * len(r8))) if r8 else None
        return {
            "n": n,
            "cust": len({d["cust"] for d in rows if d["cust"]}),
            "重大": sum(1 for d in rows if d["sev"] == "重大"),
            "严重": sum(1 for d in rows if d["sev"] == "严重"),
            "一般": sum(1 for d in rows if d["sev"] == "一般"),
            "超时": to, "超时率": (to / n) if n else None,
            "平均回复": (sum(rh) / len(rh)) if rh else None,
            "平均关闭": (sum(ch) / len(ch)) if ch else None,
            "关闭": cl, "关闭率": (cl / n) if n else None,
            "8D": dr,
            "复发": sum(1 for d in rows if d.get("recur")),
        }

    # 一、明细
    ws = wb.active
    ws.title = "明细"
    ws["A1"] = f"客诉台账（基准日 {today.isoformat()}）"
    ws["A1"].font = Font(bold=True, size=13)
    lines = [
        f"共 {total} 条客诉：客户 {len({d['cust'] for d in items if d['cust']})} 个、"
        f"产品 {len({d['prod'] for d in items if d['prod']})} 个",
        f"严重度：重大 {by_sev['重大']}、严重 {by_sev['严重']}、一般 {by_sev['一般']}"
        + (f"、认不出 {unknown_sev}" if unknown_sev else ""),
        f"回复超时 {len(timeout)} 条（超时率 {len(timeout) / total * 100:.0f}%）；"
        f"平均回复 {sum(rep_h) / len(rep_h):.1f} 小时" if rep_h else f"回复超时 {len(timeout)} 条",
        f"已关闭 {len(closed)} 条（关闭率 {len(closed) / total * 100:.0f}%）；"
        f"平均关闭时长 {sum(clo_h) / len(clo_h):.1f} 小时" if clo_h else f"已关闭 {len(closed)} 条",
        f"复发：{len(groups)} 组、涉及 {sum(g['times'] for g in groups)} 条"
        f"（同客户同产品 {RECUR_DAYS} 天内 ≥2 次，见「复发清单」和复发预警.md）",
        f"8D：需做 8D 的 {len(need8)} 条，平均完成 {d_rate * 8:.1f}/8 步" if need8 is not None and d_rate is not None
        else "8D：表里没有勾选记录",
    ]
    if meta:
        lines += list(meta)
    for i, t in enumerate(lines, 2):
        ws.cell(i, 1, t)
    hrow = 2 + len(lines) + 1
    head = ["序号", "客诉编号", "客户", "产品", "问题类型", "严重度", "受理时间", "责任部门",
            "责任人", "处理状态", "回复时间", "受理→回复(小时)", "回复时限(小时)", "是否超时",
            "超出(小时)", "关闭时间", "回复→关闭(小时)", "全程(小时)", "回访结果",
            "8D 完成", "缺哪几步", "复发", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(hrow, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.freeze_panes = ws.cell(hrow + 1, 4)
    widths = [5, 10, 12, 20, 10, 7, 16, 11, 8, 8, 16, 10, 8, 10, 8, 16, 9, 8, 9, 8, 14, 7, 22]
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    for r, d in enumerate(items, hrow + 1):
        vals = [r - hrow, d["cid"], d["cust"], d["prod"], d["type"], d["sev"] or d["sev_raw"],
                d["accept"], d["dept"], d["owner"], d["status"] or d["status_raw"],
                d["reply"], d["reply_h"], d["sla_h"], d["verdict"], d["over_h"],
                d["close"], d["close_h"], d["total_h"], d["follow"] or d["follow_raw"],
                f"{d['d_n']}/8" if d["d_has_cols"] else "—",
                "、".join(f"D{k}" for k in d["d_missing"]) if d["d_has_cols"] and d["needs_8d"] else "",
                f"第 {d['recur']} 组（第 {d['recur_nth']} 次）" if d["recur"] else "",
                "；".join(d["flags"])]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            if j in (7, 11, 16):
                c.number_format = "yyyy-mm-dd hh:mm"
            elif j in (12, 13, 15, 17, 18):
                c.number_format = "0.0"
            if j in (1, 6, 10, 14, 20, 22):
                c.alignment = Alignment(horizontal="center")
        if d["verdict"].startswith("超时"):
            for j in (11, 13, 14, 15):
                ws.cell(r, j).fill = red
        elif d["verdict"] == "计时中" and d["sla_h"]:
            ws.cell(r, 13).fill = yellow
        if d["sev"] == "重大":
            ws.cell(r, 6).font = Font(bold=True, color="C00000")
        if d["recur"]:
            ws.cell(r, 22).fill = yellow
        if d["status"] == "已关闭":
            for j in (10,):
                ws.cell(r, j).fill = grey

    def table_sheet(title, head, rows, widths_, num_cols=(), pct_cols=(), h_col=()):
        sh = wb.create_sheet(title)
        for j, h in enumerate(head, 1):
            c = sh.cell(1, j, h)
            c.font = Font(bold=True)
            c.fill = head_fill
            c.alignment = Alignment(horizontal="center", wrap_text=True)
        sh.freeze_panes = "B2"
        for j, w in enumerate(widths_, 1):
            sh.column_dimensions[get_column_letter(j)].width = w
        for r, vals in enumerate(rows, 2):
            for j, v in enumerate(vals, 1):
                c = sh.cell(r, j, v)
                if j in num_cols:
                    c.number_format = "0.0"
                elif j in pct_cols:
                    c.number_format = "0%"
                elif isinstance(v, (int, float)) and j > 1:
                    c.number_format = "0"
                if j in h_col:
                    c.alignment = Alignment(horizontal="center")
        return sh

    # 二、按产品
    prods = sorted({d["prod"] for d in items if d["prod"]})
    rows = []
    for p in prods:
        s = stat([d for d in items if d["prod"] == p])
        rows.append([p, s["n"], s["cust"], s["重大"], s["严重"], s["一般"], s["超时"], s["超时率"],
                     s["平均回复"], s["平均关闭"], s["关闭"], s["关闭率"], s["复发"], s["8D"]])
    miss = [d for d in items if not d["prod"]]
    if miss:
        s = stat(miss)
        rows.append(["（没写产品）", s["n"], s["cust"], s["重大"], s["严重"], s["一般"], s["超时"],
                     s["超时率"], s["平均回复"], s["平均关闭"], s["关闭"], s["关闭率"], s["复发"], s["8D"]])
    rows.sort(key=lambda r: (-r[1], r[0]))
    table_sheet("按产品",
                ["产品", "客诉数", "客户数", "重大", "严重", "一般", "超时数", "超时率",
                 "平均回复(小时)", "平均关闭(小时)", "已关闭", "关闭率", "复发数", "8D 完成率"],
                rows, [24, 8, 8, 7, 7, 7, 8, 8, 12, 12, 8, 8, 8, 10],
                num_cols=(9, 10), pct_cols=(8, 12, 14), h_col=(2, 3, 4, 5, 6, 7, 11, 13))

    # 三、按问题类型
    types = sorted({d["type"] or "其他" for d in items})
    rows = []
    for t in types:
        rs = [d for d in items if (d["type"] or "其他") == t]
        s = stat(rs)
        rows.append([t, s["n"], s["n"] / total if total else None, s["重大"], s["严重"], s["一般"],
                     s["超时"], s["平均回复"], s["平均关闭"], s["复发"]])
    rows.sort(key=lambda r: (-r[1], r[0]))
    table_sheet("按问题类型",
                ["问题类型", "客诉数", "占比", "重大", "严重", "一般", "超时数",
                 "平均回复(小时)", "平均关闭(小时)", "复发数"],
                rows, [14, 8, 8, 7, 7, 7, 8, 12, 12, 8],
                num_cols=(8, 9), pct_cols=(3,), h_col=(2, 4, 5, 6, 7, 10))

    # 四、按部门
    depts = sorted({d["dept"] for d in items if d["dept"]})
    rows = []
    for dp in depts:
        rs = [d for d in items if d["dept"] == dp]
        s = stat(rs)
        left = s["n"] - s["关闭"]
        if s["超时率"] and s["超时率"] >= 0.5 and left:
            advice = "超时多、还没关完：把受理后 24 小时内的首响定成人"
        elif s["超时率"] and s["超时率"] >= 0.3:
            advice = "首响经常压线：设一个定时提醒，超时前 4 小时预警"
        elif left:
            advice = f"{left} 条还没关闭：逐条定完成日"
        else:
            advice = "关闭和响应都正常，保持"
        rows.append([dp, s["n"], s["n"] / total if total else None, s["重大"], s["严重"], s["超时"],
                     s["超时率"], s["平均回复"], s["关闭"], left, s["8D"], advice])
    rows.sort(key=lambda r: (-r[1], r[0]))
    table_sheet("按部门",
                ["责任部门", "客诉数", "占比", "重大", "严重", "超时数", "超时率",
                 "平均回复(小时)", "已关闭", "未关闭", "8D 完成率", "建议"],
                rows, [14, 8, 8, 7, 7, 8, 8, 12, 8, 8, 10, 40],
                num_cols=(8,), pct_cols=(3, 7, 11), h_col=(2, 4, 5, 6, 9, 10))

    # 五、超时清单
    ws5 = wb.create_sheet("超时清单")
    head = ["序号", "客诉编号", "客户", "产品", "严重度", "受理时间", "应回复(小时)", "回复时间",
            "用时(小时)", "超出(小时)", "处理状态", "责任部门", "责任人", "建议"]
    for j, h in enumerate(head, 1):
        c = ws5.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws5.freeze_panes = "C2"
    for j, w in enumerate([5, 10, 12, 20, 7, 16, 10, 16, 9, 9, 9, 11, 8, 30], 1):
        ws5.column_dimensions[get_column_letter(j)].width = w
    rows = sorted([d for d in items if d["verdict"].startswith("超时")],
                  key=lambda x: -(x["over_h"] or 0))
    for r, d in enumerate(rows, 2):
        if d["verdict"] == "超时（未回复）":
            advice = f"还没回复：今天补首响，并跟客户说明处理进度（已超 {d['over_h']:.0f} 小时）"
        else:
            advice = f"已超 {d['over_h']:.0f} 小时：写清超时原因，下次提前 4 小时预警"
        vals = [r - 1, d["cid"], d["cust"], d["prod"], d["sev"], d["accept"], d["sla_h"],
                d["reply"], d["reply_h"] if d["reply_h"] is not None else "未回复",
                round(d["over_h"], 1) if d["over_h"] is not None else None,
                d["status"], d["dept"], d["owner"], advice]
        for j, v in enumerate(vals, 1):
            c = ws5.cell(r, j, v)
            if j == 6:
                c.number_format = "yyyy-mm-dd hh:mm"
            elif j == 8 and isinstance(v, datetime):
                c.number_format = "yyyy-mm-dd hh:mm"
            elif j in (7, 9, 10):
                c.number_format = "0.0"
        if d["sev"] == "重大":
            ws5.cell(r, 5).fill = red
    if not rows:
        ws5.cell(2, 1, "—")
        ws5.cell(2, 2, "没有超时的客诉")

    # 六、复发清单
    ws6 = wb.create_sheet("复发清单")
    head = ["复发组", "客户", "产品", "次数", "首次受理", "最近受理", "最短间隔(天)",
            "客诉编号", "严重度", "已关闭", "建议"]
    for j, h in enumerate(head, 1):
        c = ws6.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws6.freeze_panes = "C2"
    for j, w in enumerate([7, 12, 22, 6, 16, 16, 10, 34, 8, 8, 40], 1):
        ws6.column_dimensions[get_column_letter(j)].width = w
    for r, g in enumerate(groups, 2):
        it = g["items"]
        sev = max((x["sev"] for x in it if x["sev"]), key=lambda s: SEV_ORDER.index(s)) if any(x["sev"] for x in it) else ""
        cl = sum(1 for x in it if x["status"] == "已关闭")
        advice = ("同客户同产品反复出问题：把它按 8D 重开一次，根因（D4）没找对就会一直复发"
                  if g["times"] >= 3 else "改成专项：查上次的 D4/D5 有没有真的执行，再和客户对一次改进计划")
        vals = [g["gid"], g["cust"], g["prod"], g["times"], g["first"], g["last"], g["min_gap"],
                "、".join(x["cid"] for x in it), sev, cl, advice]
        for j, v in enumerate(vals, 1):
            c = ws6.cell(r, j, v)
            if j in (5, 6):
                c.number_format = "yyyy-mm-dd hh:mm"
        for j in (1, 4, 7, 9, 10):
            ws6.cell(r, j).alignment = Alignment(horizontal="center")
        if g["times"] >= 3:
            for j in (1, 4):
                ws6.cell(r, j).fill = red
    if not groups:
        ws6.cell(2, 1, "—")
        ws6.cell(2, 2, "没有复发")

    wb.save(str(out))
    return {
        "total": total, "by_sev": by_sev, "timeout": len(timeout), "closed": len(closed),
        "avg_reply": (sum(rep_h) / len(rep_h)) if rep_h else None,
        "d_rate": d_rate, "need8": len(need8),
    }


# ---------- Word ----------

class Doc:
    def __init__(self):
        from docx import Document
        from docx.shared import Cm
        self.d = Document()
        sec = self.d.sections[0]
        sec.page_width, sec.page_height = Cm(21), Cm(29.7)
        sec.top_margin = sec.bottom_margin = Cm(2.0)
        sec.left_margin = sec.right_margin = Cm(2.0)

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
        f.line_spacing = 1.35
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

    def page_break(self):
        self.d.add_page_break()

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


def report_docx(out, items, groups, today, sla, all8d, src):
    d = Doc()
    need = [x for x in items if all8d or x["needs_8d"]]
    by_sev = {k: sum(1 for x in items if x["sev"] == k) for k in SEV_ORDER}
    timeout = [x for x in items if x["verdict"].startswith("超时")]
    closed = [x for x in items if x["status"] == "已关闭"]
    miss_cnt = {k: sum(1 for x in need if k in x["d_missing"]) for k in range(1, 9)}
    worst = sorted(miss_cnt.items(), key=lambda kv: -kv[1])[:3]

    d.p("客诉 8D 报告", 20, "黑体", True, center=True, after=2)
    d.p(f"基准日 {today.isoformat()}　｜　共 {len(items)} 条客诉　｜　来源：{src}", 9.5,
        color=(110, 110, 110), center=True, after=10)

    d.h("一、结论")
    d.p(f"· 客诉：{len(items)} 条，重大 {by_sev['重大']}、严重 {by_sev['严重']}、一般 {by_sev['一般']}"
        + (f"、严重度认不出 {sum(1 for x in items if not x['sev'])}" if any(not x["sev"] for x in items) else "")
        + "。", after=3)
    d.p(f"· 回复超时 {len(timeout)} 条（重大 {sum(1 for x in timeout if x['sev'] == '重大')}、"
        f"严重 {sum(1 for x in timeout if x['sev'] == '严重')}、一般 {sum(1 for x in timeout if x['sev'] == '一般')}）。",
        after=3)
    d.p(f"· 已关闭 {len(closed)} 条，关闭率 {len(closed) / len(items) * 100:.0f}%。" if items else "· 没有客诉。", after=3)
    d.p(f"· 复发 {len(groups)} 组、涉及 {sum(g['times'] for g in groups)} 条客诉"
        f"（同客户同产品 {RECUR_DAYS} 天内 ≥2 次）。", after=3)
    if need:
        done = sum(x["d_n"] for x in need)
        lack = "、".join(D_NAMES[k] for k, v in worst if v)
        d.p(f"· 8D：本报告收录 {len(need)} 条，平均完成 {done / len(need):.1f}/8 步"
            + (f"；缺得最多的是 {lack}。" if lack else "；八步都勾齐了。"), after=3)
    else:
        d.p("· 8D：表里没有符合条件的客诉（重大客诉或已勾选 8D 步骤）。", after=3)

    if not need:
        d.hint("没有可出 8D 的客诉：表里既没有重大客诉，也没有任何 D1–D8 勾选。"
               "加一列「8D 步骤」写 D1、D2…，或加上 D1–D8 八列勾选，再跑一次。")
        d.save(out)
        return 0

    d.hint(f"收录规则：{'全部客诉（--all-8d）' if all8d else '重大客诉 + 已勾选 8D 步骤的客诉'}；"
           "每条一页，D1–D8 的「记录」栏由责任人填写后交客户。")

    for k, x in enumerate(need, 1):
        d.page_break()
        d.p(f"{x['cid']}　{x['cust'] or '（没写客户）'}｜{x['prod'] or '（没写产品）'}", 14, "黑体", True,
            after=2)
        sev_txt = x["sev"] or x["sev_raw"] or "未填"
        d.p(f"严重度 {sev_txt}　｜　处理状态 {x['status'] or x['status_raw'] or '未填'}　｜　"
            f"8D 完成 {x['d_n']}/8 步", 9.5, color=(110, 110, 110), after=6)

        meta = [["客诉编号", x["cid"]],
                ["客户", x["cust"]],
                ["产品", x["prod"]],
                ["严重度 / 问题类型", f"{sev_txt} / {x['type'] or '其他'}"],
                ["受理时间", fmt_dt(x["accept"])],
                ["责任部门 / 责任人", f"{x['dept'] or '—'} / {x['owner'] or '—'}"],
                ["回复时间（用时）", (f"{fmt_dt(x['reply'])}（{x['reply_h']:.1f} 小时"
                                      + (f"，时限 {x['sla_h']:g} 小时" if x["sla_h"] else "")
                                      + f"，{x['verdict']}）"
                                      if x["reply"] and x["reply_h"] is not None else
                                      f"未回复（{x['verdict']}）")],
                ["关闭时间", fmt_dt(x["close"]) or "未关闭"],
                ["客户回访结果", x["follow"] or x["follow_raw"] or "未回访"],
                ["问题描述", x["issue"] or "（表里没写，补上客户的原始描述）"]]
        d.table(["项目", "内容"], meta, [4.2, 12.4], size=9.5)

        d.p("D1–D8 整改记录", 12, "黑体", True, before=6, after=3)
        rows = []
        for k2 in range(1, 9):
            done = "✔ 已完成" if x["d"].get(k2) else ("未完成" if x["d_has_cols"] else "—")
            if k2 == 2 and x["issue"]:
                rec = x["issue"]
            elif k2 == 1:
                rec = f"组长：{x['owner'] or '（待定）'}；成员：{x['dept'] or '（待定）'}及相关工序"
            else:
                rec = "（待填：结论、负责人、日期）"
            rows.append([D_NAMES[k2], D_REQ[k2], done, rec])
        d.table(["步骤", "本步要求", "完成", "记录（结论 / 负责人 / 日期）"], rows,
                [2.6, 5.6, 1.9, 6.5], size=8.5)
        if x["d_missing"]:
            d.hint("还缺：" + "、".join(D_NAMES[k2] for k2 in x["d_missing"]) +
                   "。8D 没走完就关客诉，同类问题大概率还会回来（见复发预警）。")
        d.hint(f"第 {k}/{len(need)} 页　｜　本页由客诉台账自动生成，D1–D8 内容需责任人填写并签字。")

    d.page_break()
    d.h("附：口径和没算的")
    for t in [
        f"回复时限（受理到首次回复）：重大 {sla['重大']:g} 小时、严重 {sla['严重']:g} 小时、"
        f"一般 {sla['一般']:g} 小时；可用 --sla 改。关闭没有设统一时限，按公司制度走。",
        f"复发：同一客户 + 同一产品，{RECUR_DAYS} 天内受理 {RECUR_N} 次及以上；窗口和次数可用 "
        "--recur-days / --recur-n 改。",
        "8D 完成度只按表里勾选的 D1–D8 算，勾了不等于做对了；D4 根因没验证的，D5 措施多半无效。",
        "时长按表里的时间算到小时；只有日期没有时刻的按当天 00:00 算，一天之内的时间差会失准。",
        "不算：赔偿金额、退货换货成本、客户索赔时效、质量成本；这些要结合合同和财务数据单独算。",
        "涉及产品安全、人身伤害、批量召回的重大客诉，先按公司应急流程上报，别只走台账。",
    ]:
        d.p("· " + t)
    d.p()
    d.hint(DISCLAIM)
    d.save(out)
    return len(need)


# ---------- 复发预警 ----------

def warn_md(out, groups, items, today, recur_days, recur_n):
    lines = [f"# 客诉复发预警（{today.isoformat()}）", ""]
    lines.append(f"> 口径：同一客户 + 同一产品，{recur_days} 天内受理 {recur_n} 次及以上算复发；按受理时间算。")
    lines.append("")
    if not groups:
        lines.append("## 结论")
        lines.append("")
        lines.append("没有复发：没有客户在同一产品上于窗口期内重复投诉。")
        out.write_text("\n".join(lines) + "\n", encoding="utf-8")
        return 0
    n_items = sum(g["times"] for g in groups)
    lines += ["## 结论", "",
              f"- 复发 **{len(groups)} 组**，涉及 **{n_items} 条**客诉"
              f"（占全部 {len(items)} 条的 {n_items / len(items) * 100:.0f}%）。",
              f"- 其中 3 次及以上的 **{sum(1 for g in groups if g['times'] >= 3)} 组**，"
              "按 8D 重开，别再按单条客诉处理。",
              ""]
    lines += ["## 复发清单", "",
              "| 组 | 客户 | 产品 | 次数 | 首次受理 | 最近受理 | 最短间隔 | 严重度 | 已关闭 | 客诉编号 |",
              "|---|---|---|---|---|---|---|---|---|---|"]
    for g in groups:
        it = g["items"]
        sev = ""
        if any(x["sev"] for x in it):
            sev = max((x["sev"] for x in it), key=lambda s: SEV_ORDER.index(s))
        cl = sum(1 for x in it if x["status"] == "已关闭")
        lines.append(f"| {g['gid']} | {g['cust']} | {g['prod']} | {g['times']} | "
                     f"{g['first'].strftime('%Y-%m-%d %H:%M')} | {g['last'].strftime('%Y-%m-%d %H:%M')} | "
                     f"{g['min_gap']} 天 | {sev or '—'} | {cl}/{g['times']} | "
                     f"{'、'.join(x['cid'] for x in it)} |")
    lines += ["", "## 每条怎么处理", ""]
    for g in groups:
        it = g["items"]
        sev = max((x["sev"] for x in it if x["sev"]), key=lambda s: SEV_ORDER.index(s)) if any(x["sev"] for x in it) else "—"
        miss = sorted({k for x in it if x["d_n"] for k in x["d_missing"]})
        lines.append(f"### 第 {g['gid']} 组：{g['cust']}｜{g['prod']}（{g['times']} 次，最高严重度 {sev}）")
        lines.append("")
        lines.append(f"- 时间线：" + " → ".join(
            f"{x['accept'].strftime('%m-%d')}（{x['cid']}，{x['sev'] or '未填'}）" for x in it))
        if not any(x["d_n"] for x in it):
            lines.append("- 上次 8D：这一组都没走 8D，复发原因只能从客诉记录里看")
        else:
            lines.append("- 上次 8D 缺的步骤：" + ("、".join(D_NAMES[k] for k in miss) if miss else "八步都走了"))
        if g["times"] >= 3:
            lines.append("- 建议：按 8D 重开，D4 根因要复现验证；同时查客户端的批次和使用条件，"
                         "确认是产品问题还是应用问题。")
        else:
            lines.append("- 建议：核对上次 D5 纠正措施有没有落地、D7 预防再发有没有更新到检验标准，"
                         "再给客户一份书面改进说明。")
        lines.append("")
    lines += ["---", "",
              f"复发是管理提醒，不是结论：同一客户同产品在 {recur_days} 天内多次投诉，也可能是同一批货、"
              "同一个应用场景引发的，先核对批次号再定性。", ""]
    out.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return len(groups)


# ---------- 命令 ----------

def base_date(a):
    if getattr(a, "today", None):
        d = parse_date(a.today)
        if d is None:
            raise hk.UserError("--today 要写成 2026-12-05 这样")
        return d
    return date.today()


def parse_sla(s):
    out = dict(DEFAULT_SLA)
    if not s:
        return out
    for part in re.split(r"[,，;；]", str(s)):
        part = part.strip()
        if not part:
            continue
        m = re.fullmatch(r"(.+?)\s*[=:：]\s*(\d+(?:\.\d+)?)", part)
        if not m:
            raise hk.UserError('--sla 要写成「重大=24,严重=48,一般=72」这样')
        k = sev_norm(m.group(1))
        if not k:
            raise hk.UserError(f"--sla 里认不出严重度「{m.group(1)}」，只能写 重大 / 严重 / 一般")
        out[k] = float(m.group(2))
    return out


def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    rows, sheet = read_rows(f, getattr(a, "sheet", None))
    hrow, cols, dcols = find_header(rows)
    if hrow is None or "cust" not in cols:
        raise hk.UserError("没认出「客户」列：表头写上 客户 / 客户名称，表头放在前几行，别合并单元格")
    if "prod" not in cols:
        raise hk.UserError("没认出「产品」列：按产品统计和复发判断都靠它，表头写成 产品 / 产品名称")
    if "accept" not in cols:
        raise hk.UserError("没认出「受理时间」列：超时和复发都靠它算，表头写成 受理时间 / 受理日期")
    recs = parse_rows(rows, hrow, cols, dcols)
    if not recs:
        raise hk.UserError("表头认出来了，但一条客诉也没读到：检查是不是从表头下面就开始空着")
    today = base_date(a)
    sla = parse_sla(getattr(a, "sla", None))
    recur_days = getattr(a, "recur_days", RECUR_DAYS) or RECUR_DAYS
    recur_n = getattr(a, "recur_n", RECUR_N) or RECUR_N
    if recur_days <= 0:
        raise hk.UserError("--recur-days 要是正数（默认 90 天）")
    if recur_n < 2:
        raise hk.UserError("--recur-n 至少是 2：1 条不算复发")
    items = [enrich(r, today, sla) for r in recs]
    groups = mark_recurrence(items, recur_days, recur_n)
    prob = validate(items, cols, today)
    return f, sheet, cols, dcols, items, groups, prob, today, sla, recur_days, recur_n


def cmd_ledger(a):
    f, sheet, cols, dcols, items, groups, prob, today, sla, recur_days, recur_n = load(a)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(out_dir / "客诉台账.xlsx")
    doc = hk.new_path(out_dir / "8D报告.docx")
    md = hk.new_path(out_dir / "复发预警.md")

    meta = [f"数据来源：{f.name}（工作表「{sheet}」），按 {today.isoformat()} 算；表改过之后要重新跑。",
            f"回复时限：重大 {sla['重大']:g} 小时、严重 {sla['严重']:g} 小时、一般 {sla['一般']:g} 小时。"]
    st = ledger_xlsx(xls, items, groups, today, sla, meta)
    n8 = report_docx(doc, items, groups, today, sla, bool(getattr(a, "all_8d", False)),
                     f"{f.name} · {sheet}")
    warn_md(md, groups, items, today, recur_days, recur_n)

    bad = [p for p in prob if p[0] == "✘"]
    warn = [p for p in prob if p[0] == "⚠"]
    timeout = sorted([d for d in items if d["verdict"].startswith("超时")],
                     key=lambda x: -(x["over_h"] or 0))
    closed = [d for d in items if d["status"] == "已关闭"]

    print(f"读表：{f.name}（工作表「{sheet}」）　{len(items)} 条客诉")
    print(f"基准日 {today.isoformat()}　回复时限：重大 {sla['重大']:g} 小时、严重 {sla['严重']:g} 小时、"
          f"一般 {sla['一般']:g} 小时　复发：{recur_days} 天内 {recur_n} 次")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(ROLE_NAME[r] for r in ROLE_ORDER if r in cols)
          + (f"；8D 勾选列 {len(dcols)} 列" if dcols else "；没有 D1–D8 勾选列"))

    print(f"\n一、响应（超时 {len(timeout)} 条，"
          f"平均回复 {st['avg_reply']:.1f} 小时）" if st["avg_reply"] is not None
          else f"\n一、响应（超时 {len(timeout)} 条）")
    rows = [[d["cid"], d["cust"][:10], d["prod"][:14], d["sev"] or "—", fmt_dt(d["accept"]),
             d["reply_h"] if d["reply_h"] is not None else "未回复",
             f"{d['sla_h']:g}" if d["sla_h"] else "—",
             (f"+{d['over_h']:.1f}" if d["over_h"] is not None else ""), d["verdict"]]
            for d in timeout[:10]]
    if rows:
        print_table(["编号", "客户", "产品", "严重度", "受理", "用时", "时限", "超出", "判定"], rows)
        if len(timeout) > 10:
            print(f"  （还有 {len(timeout) - 10} 条，见「超时清单」）")
    else:
        print("  没有超时的。")

    print(f"\n二、分布（重大 {st['by_sev']['重大']}、严重 {st['by_sev']['严重']}、"
          f"一般 {st['by_sev']['一般']}；已关闭 {len(closed)} 条）")
    prods = sorted({d["prod"] for d in items if d["prod"]})
    rows = []
    for p in prods:
        rs = [d for d in items if d["prod"] == p]
        to = sum(1 for d in rs if d["verdict"].startswith("超时"))
        rg = sum(1 for d in rs if d.get("recur"))
        rows.append([p[:20], len(rs), sum(1 for d in rs if d["sev"] == "重大"),
                     sum(1 for d in rs if d["sev"] == "严重"), to, rg])
    rows.sort(key=lambda r: (-r[1], r[0]))
    if rows:
        print_table(["产品", "客诉", "重大", "严重", "超时", "复发"], rows[:8])
    types = {}
    for d in items:
        t = d["type"] or "其他"
        types[t] = types.get(t, 0) + 1
    print("  问题类型：" + "、".join(f"{k} {v}" for k, v in
                                   sorted(types.items(), key=lambda kv: -kv[1])))

    print(f"\n三、8D（需做 {st['need8']} 条，平均完成 "
          f"{st['d_rate'] * 8:.1f}/8 步）" if st["d_rate"] is not None else "\n三、8D（表里没有勾选记录）")
    need = [d for d in items if d["needs_8d"] and d["d_has_cols"]][:6]
    for d in need:
        miss = "、".join(f"D{k}" for k in d["d_missing"])
        print(f"  {d['cid']} {d['cust']}｜{d['prod'][:14]}：{d['d_n']}/8"
              + (f"，缺 {miss}" if miss else "，已走完"))

    print(f"\n四、复发：{len(groups)} 组、{sum(g['times'] for g in groups)} 条"
          f"（同一客户同一产品 {recur_days} 天内 {recur_n} 次及以上）")
    for g in groups[:6]:
        print(f"  第 {g['gid']} 组 {g['cust']}｜{g['prod'][:16]}：{g['times']} 次，"
              f"{g['first'].strftime('%m-%d')} 至 {g['last'].strftime('%m-%d')}，最短间隔 {g['min_gap']} 天")

    print(f"\n数据检查：✘ {len(bad)} 条，⚠ {len(warn)} 条" + ("（先跑 check 看怎么改）" if bad else ""))

    print("\n已生成：")
    print(f"  {xls}")
    print("    6 张表：明细（一行一条，带时长/超时/8D/复发标记）、按产品、按问题类型、按部门、"
          "超时清单、复发清单")
    print(f"  {doc}")
    print(f"    8D 报告：{n8} 条客诉一页，D1–D8 表" if n8 else "    8D 报告：表里没有可出的客诉")
    print(f"  {md}")
    print(f"    复发预警：{len(groups)} 组")
    print("\n超时和复发是提醒，不直接用于考核；时限可按公司口径用 --sla 改。")
    return 0


def cmd_check(a):
    f, sheet, cols, dcols, items, groups, prob, today, sla, recur_days, recur_n = load(a)
    bad = [p for p in prob if p[0] == "✘"]
    warn = [p for p in prob if p[0] == "⚠"]
    info = [p for p in prob if p[0] == "·"]

    print(f"客诉数据检查：{f.name}（工作表「{sheet}」）　{len(items)} 条　基准日 {today.isoformat()}")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(ROLE_NAME[r] for r in ROLE_ORDER if r in cols))
    for role in ("cust", "prod", "accept"):
        if role not in cols:
            print(f"  ✘ 缺列：{ROLE_NAME[role]}")
    if not dcols:
        print("  ⚠ 没有 D1–D8 勾选列：8D 完成度算不出来（可以加八列，或一列「8D 步骤」）")
    print()

    def dump(items_, tag, head):
        if not items_:
            print(f"{tag} {head}（0）")
            return
        print(f"{tag} {head}（{len(items_)}）")
        for i, (lv, cid, rn, what, fix) in enumerate(items_, 1):
            print(f"  {i}. {cid}（第 {rn} 行）　{what}")
            print(f"     怎么改：{fix}")

    dump(bad, "✘", "必须改：不改的话超时、关闭时长和复发都会算错")
    print()
    dump(warn, "⚠", "留意：状态、时间或回访对不上")
    print()
    dump(info, "·", "看情况：8D 和回访的缺口")

    print(f"\n合计：{len(items)} 条，✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
    if bad:
        print("先把 ✘ 改掉，再跑 ledger；不然超时清单和复发判断都不可信。")
    else:
        print("✘ 没有；可以跑 ledger 出客诉台账、8D 报告和复发预警。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    today = base_date(a)

    def t(days_ago, hh=9, mm=0):
        return datetime.combine(today - timedelta(days=days_ago), time(hh, mm))

    # 编号, 客户, 产品, 问题描述, 严重度, 受理, 责任部门, 责任人, 状态, 回复, 关闭, 回访, 8D
    rows = [
        ("C001", "华东机械", "HK-2000 伺服驱动器", "上电后无显示，客户产线停机", "重大",
         t(100, 9, 20), "品质部", "周立", "已关闭", t(100, 15, 10), t(95, 17, 0), "满意", "D1-D8"),
        ("C002", "华东机械", "HK-2000 伺服驱动器", "运行 200 小时后报过流报警", "严重",
         t(80, 14, 10), "研发部", "陈工", "已关闭", t(79, 20, 20), t(68, 16, 30), "满意", "D1-D6"),
        ("C003", "华东机械", "HK-2000 伺服驱动器", "风扇噪音偏大，客户车间嫌吵", "一般",
         t(60, 10, 5), "品质部", "李敏", "已关闭", t(57, 18, 5), t(40, 11, 0), "不满意", "D1-D3"),
        ("C004", "南方电子", "HK-500 电源模块", "输出电压偏低，实测比标称低 8%", "严重",
         t(70, 11, 30), "品质部", "周立", "已关闭", t(69, 7, 30), t(62, 15, 0), "满意", "D1-D8"),
        ("C005", "南方电子", "HK-500 电源模块", "空载发热明显，外壳烫手", "严重",
         t(25, 9, 40), "研发部", "吴凡", "已关闭", t(24, 11, 40), t(19, 10, 0), "满意", "D1-D5"),
        ("C006", "恒信装备", "HK-3100 变频器", "到货外包装破损，两台外壳有划痕", "一般",
         t(45, 16, 0), "供应链部", "何静", "已关闭", t(45, 20, 0), t(42, 9, 0), "满意", ""),
        ("C007", "远达自动化", "HK-88 传感器", "安装孔尺寸不符，装不上客户的支架", "严重",
         t(40, 8, 50), "品质部", "李敏", "已关闭", t(38, 12, 50), t(30, 14, 0), "不满意", "D1-D4"),
        ("C008", "金泰精密", "HK-2000 伺服驱动器", "交期延误一周，客户停线等料", "一般",
         t(35, 13, 15), "供应链部", "何静", "已关闭", t(35, 15, 15), t(33, 10, 0), "满意", ""),
        ("C009", "华东机械", "HK-500 电源模块", "认证资料没随货发，客户报关被卡", "一般",
         t(30, 10, 0), "售后部", "赵倩", "处理中", None, None, "", ""),
        ("C010", "新元重工", "HK-3100 变频器", "现场频繁跳闸，客户已停机", "重大",
         t(5, 8, 30), "研发部", "陈工", "处理中", None, None, "", "D1-D2"),
        ("C011", "恒信装备", "HK-88 传感器", "售后电话连打两天没人接", "一般",
         t(1, 9, 0), "售后部", "赵倩", "未处理", None, None, "", ""),
        ("C012", "金泰精密", "", "显示屏有坏点，客户要求换新", "一般",
         t(1, 14, 20), "品质部", "李敏", "未处理", None, None, "", ""),
        ("C013", "远达自动化", "HK-2000 伺服驱动器", "运行噪音大，怀疑轴承", "严重",
         t(12, 9, 10), "品质部", "周立", "已关闭", t(11, 17, 10), t(7, 10, 0), "满意", "D1-D4"),
        ("C014", "华东机械", "HK-88 传感器", "说明书接线图印错，现场接反", "一般",
         t(20, 10, 30), "研发部", "吴凡", "已关闭", t(20, 22, 30), t(16, 9, 0), "未回访", ""),
        ("C015", "新元重工", "HK-500 电源模块", "输入电压范围与样本不符", "重大",
         t(55, 15, 0), "研发部", "陈工", "已关闭", t(54, 11, 0), t(40, 13, 0), "满意", "D1-D8"),
        ("C016", "南方电子", "HK-3100 变频器", "少发 2 台，客户要求补发", "很高",
         t(8, 10, 15), "供应链部", "何静", "已关闭", t(8, 13, 15), t(7, 9, 0), "满意", ""),
        ("C017", "恒信装备", "HK-2000 伺服驱动器", "保修期内烧毁，客户要求免费更换", "严重",
         t(90, 9, 0), "售后部", "赵倩", "已关闭", t(89, 9, 0), t(80, 15, 0), "满意", "D1-D8"),
        ("C018", "金泰精密", "HK-88 传感器", "精度漂移超标，客户抽检不合格", "严重",
         t(15, 11, 0), "品质部", "李敏", "已关闭", t(13, 10, 0), t(6, 16, 0), "满意", "D1-D8"),
        ("C019", "新元重工", "HK-3100 变频器", "随机资料没有中文版", "一般",
         t(60, 14, 0), "售后部", "赵倩", "已关闭", t(60, 19, 0), t(53, 10, 0), "满意", ""),
        ("C020", "远达自动化", "HK-3100 变频器", "项目交期要提前两周，客户催得紧", "严重",
         t(18, 10, 0), "供应链部", "何静", "已回复", t(17, 22, 0), None, "未回访", ""),
        ("C021", "华东机械", "HK-500 电源模块", "保修期内拒修，客户很不满", "严重",
         t(22, 9, 30), "售后部", "赵倩", "处理完了", t(21, 21, 30), t(16, 10, 0), "不满意", "D1-D5"),
        ("C022", "恒信装备", "HK-3100 变频器", "到货没有合格证", "一般",
         t(65, 10, 0), "品质部", "周立", "已关闭", t(67, 10, 0), t(62, 15, 0), "满意", ""),
        ("C023", "南方电子", "HK-88 传感器", "包装标签型号印错，客户入库对不上", "一般",
         t(10, 15, 30), "供应链部", "何静", "处理中", None, None, "", ""),
        ("C024", "金泰精密", "HK-2000 伺服驱动器", "客户投诉响应太慢，邮件三天没人回", "一般",
         t(2, 11, 0), "售后部", "赵倩", "未处理", None, None, "", ""),
    ]
    # 故意留两处时间写法问题：一条受理只写月日，一条回复早于受理
    rows[10] = ("C011", "恒信装备", "HK-88 传感器", "售后电话连打两天没人接", "一般",
                "11月28日 09:00", "售后部", "赵倩", "未处理", None, None, "", "")

    head = ["客诉编号", "客户", "产品", "问题描述", "严重度", "受理时间", "责任部门", "责任人",
            "处理状态", "回复时间", "关闭时间", "客户回访结果",
            "D1", "D2", "D3", "D4", "D5", "D6", "D7", "D8", "备注"]
    out = Path(a.out).expanduser() if a.out else Path.cwd() / "客诉记录.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "客诉记录.xlsx"
    out = hk.new_path(out)

    wb = Workbook()
    ws = wb.active
    ws.title = "客诉记录"
    ws["A1"] = "示例客诉记录（客户、产品、时间都是编的，只用来试 check / ledger）"
    ws["A1"].font = Font(bold=True, size=12)
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(rows, 3):
        notes = {
            "C001": "客户已复购，8D 归档",
            "C003": "复发：同客户同产品 90 天内第 3 次",
            "C009": "客户每天催一次",
            "C010": "客户已停机，等 D3 围堵方案",
            "C021": "状态写成「处理完了」，check 会报",
        }
        vals = list(row[:12]) + [None] * 8 + [notes.get(row[0], "")]
        for k in parse_8d_text(row[12]):
            vals[11 + k] = "✔"
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            if j in (6, 10, 11):
                c.number_format = "yyyy-mm-dd hh:mm"
            if 13 <= j <= 20:
                c.alignment = Alignment(horizontal="center")
    for j, w in enumerate([10, 12, 22, 34, 7, 16, 11, 8, 9, 16, 16, 10] + [5] * 8 + [26], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "D3"
    wb.save(str(out))

    print(f"已存：{out}")
    print(f"这份示例有 {len(rows)} 条客诉，故意留了 5 处问题，用来试 check 能不能找出来：")
    print("  1. C011：受理时间写成「11月28日 09:00」，没有年份，认不出")
    print("  2. C021：状态写成「处理完了」，认不出（只能是 未处理/处理中/已回复/已关闭）")
    print("  3. C022：回复时间早于受理时间（时间倒挂）")
    print("  4. C016：严重度写成「很高」，认不出（只能是一般/严重/重大）")
    print("  5. C012：产品没填")
    print("\n其他是正常数据：华东机械的 HK-2000 在 90 天内投诉 3 次、南方电子的 HK-500 两次，会标复发；"
          "C010 是重大客诉、5 天没回复，会进超时清单；C009、C023 处理中一直没回复，也会超时。")
    print("\n接着跑：check 客诉记录.xlsx　和　ledger 客诉记录.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读客诉记录、能写客诉台账 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '?')}：能写 8D 报告 Word")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    print("复发预警是纯文本 .md，只用标准库，不需要额外装包。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="cpc.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("ledger", help="出客诉台账 Excel、8D 报告 Word 和复发预警")
    c.add_argument("file")
    c.add_argument("--sheet", help="Excel 里第几张表")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c.add_argument("--sla", help='回复时限（小时），如「重大=24,严重=48,一般=72」')
    c.add_argument("--recur-days", type=int, default=RECUR_DAYS, help="复发窗口天数（默认 90）")
    c.add_argument("--recur-n", type=int, default=RECUR_N, help="窗口内几次算复发（默认 2）")
    c.add_argument("--all-8d", action="store_true", help="8D 报告收录全部客诉（默认只收重大和已勾 8D 的）")
    c.add_argument("--today", help="按哪天算（默认今天），试数据时用")
    c = s.add_parser("check", help="查客诉表：时间格式、时间倒挂、状态、严重度、缺客户产品")
    c.add_argument("file")
    c.add_argument("--sheet")
    c.add_argument("--sla", help="回复时限（小时），如「重大=24,严重=48,一般=72」")
    c.add_argument("--recur-days", type=int, default=RECUR_DAYS)
    c.add_argument("--recur-n", type=int, default=RECUR_N)
    c.add_argument("--today", help="按哪天算（默认今天）")
    c = s.add_parser("sample", help="造一份 24 条客诉的示例表，故意留 5 处问题")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    c.add_argument("--today", help="按哪天算（默认今天）")
    return hk.run(p, {"ledger": cmd_ledger, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
