"""证照资质到期台账：读证照台账（名称、编号、持有人/主体、发证机关、发证日、有效期至、
年检要求、保管人、扫描件文件名），算剩余天数和状态（正常 / 90 天内到期 / 30 天内到期 / 已过期），
按主体和类型汇总，排续办清单（办什么、找谁、要什么材料，材料可换模板），出到期台账 Excel、
续办清单 Markdown 和到期提醒日历（提前 90/30/7 天）。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import hashlib
import json
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from pathlib import Path

import hk_route as hk

DISCLAIM = ("台账是管理参考：到期日、年检周期按表里登记的信息算，具体以证照原件、发证机关"
            "通知和当地规定为准；延续、变更、注销前先看证照副本背面的有效期和发证机关要求。")

REMIND = (90, 30, 7)          # 到期前多少天提醒（写进日历）
DEFAULT_ANNUAL = 1            # 年检要求只写「有」时，按每年一次算

ALIASES = {
    "name": ("证照名称", "证书名称", "证件名称", "资质名称", "执照名称", "名称", "证照", "证书", "证件"),
    "no": ("证照编号", "证书编号", "证件编号", "许可证号", "许可证编号", "注册号", "证照号", "编号"),
    "holder": ("持有人", "持证主体", "所属主体", "持证单位", "所属单位", "主体", "公司", "企业", "单位"),
    "issuer": ("发证机关", "发证机构", "颁发机关", "审批机关", "发证单位", "颁发单位"),
    "issued": ("发证日期", "发证日", "颁发日期", "批准日期", "起始日期", "生效日期", "发证时间"),
    "expiry": ("有效期至", "有效期限至", "到期日期", "到期日", "截止日期", "截止日", "失效日期", "有效期"),
    "annual": ("年检要求", "年检周期", "年审要求", "年检", "年审", "审核要求", "年报要求"),
    "lastreview": ("上次年检日", "上次年检日期", "最近年检日", "最近年检日期", "上次年审日", "最近年审日"),
    "keeper": ("保管人", "责任人", "负责人", "保管", "经办人"),
    "scan": ("扫描件文件名", "扫描件", "附件文件名", "文件名", "电子件", "扫描件名称"),
    "type": ("证照类型", "证书类型", "资质类型", "证件类型", "类别", "类型"),
    "note": ("备注", "说明", "注意事项"),
}

ROLE_ORDER = ["name", "type", "no", "holder", "issuer", "issued", "expiry",
              "annual", "lastreview", "keeper", "scan", "note"]

ROLE_NAME = {
    "name": "证照名称", "type": "类型", "no": "编号", "holder": "持有人/主体",
    "issuer": "发证机关", "issued": "发证日", "expiry": "有效期至",
    "annual": "年检要求", "lastreview": "上次年检日", "keeper": "保管人",
    "scan": "扫描件", "note": "备注",
}

EXCLUDE = ("合计", "小计", "总计", "序号", "说明")

LONG_TERM = ("长期", "长期有效", "无固定期限", "永久", "不设期限", "永久有效", "长期有效（无固定期限）")

STATUS_ORDER = ["已过期", "30 天内到期", "90 天内到期", "正常", "无到期日"]

# 证照类型：表里没写「类型」列时，按名称里的关键词归一类
TYPE_RULES = [
    ("营业执照", ("营业执照", "执照")),
    ("许可证", ("许可证", "经营许可", "生产许可", "排污许可", "道路运输许可")),
    ("资质证书", ("资质", "等级证书", "施工资质", "设计资质", "等级")),
    ("认证证书", ("认证", "体系", "ISO", "ISO9001", "ISO14001", "CCC", "贯标")),
    ("备案登记", ("备案", "登记", "年报", "进出口", "海关")),
    ("知识产权", ("商标", "专利", "著作权", "版权", "软著")),
]

# 续办模板：按证照类型给默认值，--template 传 JSON 可以按类型或按证照名称覆盖
TEMPLATES = {
    "营业执照": {
        "办什么": "换发营业执照（有变更的同时办变更登记），到期前先确认统一社会信用代码和住所没变",
        "找谁": "市场监督管理局登记窗口（或当地政务服务网的法人办事入口）",
        "材料": ["营业执照正、副本原件", "法定代表人身份证复印件", "股东会决议或章程修正案（有变更时）",
                 "住所使用证明（租赁合同或产权证）", "上一年度年报已报送的截图"],
    },
    "许可证": {
        "办什么": "办理许可证延续（一般到期前 30–90 天提交，别等到最后一周）",
        "找谁": "许可证上写的发证机关（延续窗口）",
        "材料": ["许可证正、副本原件", "延续申请书（发证机关模板）", "主体资格证明（营业执照复印件）",
                 "从业人员资格或健康证明", "最近一次监督检查、整改记录"],
    },
    "资质证书": {
        "办什么": "办理资质延续或重新核定等级，先核对人员、业绩、设备还满不满足标准",
        "找谁": "原发证机关（住建、行业协会或行业主管部门）",
        "材料": ["资质证书正、副本原件", "资质延续申请表", "注册人员证书和社保缴纳证明",
                 "近三年业绩清单和合同", "设备、场所证明"],
    },
    "认证证书": {
        "办什么": "安排再认证审核（监督审核一般每年一次，再认证在到期前 2–3 个月启动）",
        "找谁": "原认证机构（证书上写的认证公司）",
        "材料": ["上版证书原件", "管理手册和程序文件", "内审、管理评审记录",
                 "上次审核的不符合项关闭证据", "认证申请书和合同"],
    },
    "备案登记": {
        "办什么": "办理备案变更或延续，确认备案信息（地址、法人、经营范围）和实际一致",
        "找谁": "原备案机关（海关、商务、行业主管）",
        "材料": ["备案回执或备案表", "营业执照复印件", "法定代表人身份证明",
                 "变更事项的证明文件", "经办人授权书"],
    },
    "知识产权": {
        "办什么": "办理续展或缴费（商标到期前 12 个月内续展，专利按时交年费）",
        "找谁": "知识产权局或委托的代理机构",
        "材料": ["证书原件或电子证书", "续展/缴费申请书", "主体资格证明", "代理委托书（委托办理时）"],
    },
    "其他": {
        "办什么": "确认这张证照要不要延续、变更或注销，按发证机关的要求办",
        "找谁": "证照上写的发证机关",
        "材料": ["证照原件", "主体资格证明（营业执照复印件）", "经办人身份证和授权书"],
    },
}

# ---------- 表头 ----------

def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s\u00a0]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def detect_columns(headers):
    """先精确匹配，再按最长别名匹配，避免「有效期至」被「有效期」抢走"""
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
        score = len(cols) + (3 if "name" in cols else 0) + (2 if "expiry" in cols else 0)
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
            score = len(cols) + (3 if "name" in cols else 0) + (2 if "expiry" in cols else 0)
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


def fmt_d(d):
    return d.isoformat() if d else ""


def money(x):
    return "—" if x is None else f"{x:,.0f}"


# ---------- 规则 ----------

def status_of(left, has_expiry):
    if not has_expiry:
        return "无到期日"
    if left is None:
        return "无到期日"
    if left < 0:
        return "已过期"
    if left <= 30:
        return "30 天内到期"
    if left <= 90:
        return "90 天内到期"
    return "正常"


def is_due(it):
    return it["status"] in ("已过期", "30 天内到期", "90 天内到期")


def is_soon(it):
    return it["status"] in ("30 天内到期", "90 天内到期")


def parse_cycle(v):
    """年检要求：返回 (要不要年检 True/False/None 说不准, 周期月数, 原文)
    认：无 / 有 / 每年 / 每 2 年 / 两年 / 三年 / 半年 / 3 年一审"""
    s = str(v or "").strip().replace("　", " ")
    if not s:
        return None, None, ""
    low = s.lower().replace(" ", "")
    if low in ("无", "否", "不需要", "不用", "不年检", "不年审", "-", "—", "none", "n/a"):
        return False, None, s
    if low in ("有", "是", "需要", "要", "需年检", "需年审"):
        return True, DEFAULT_ANNUAL * 12, s
    m = re.search(r"(\d+(?:\.\d+)?)\s*年", s)
    years = float(m.group(1)) if m else None
    if years is None:
        cn = {"一": 1, "二": 2, "两": 2, "三": 3, "四": 4, "五": 5}
        m2 = re.search(r"([一二两三四五])年", s)
        if m2:
            years = cn[m2.group(1)]
    if years is None and "半年" in s:
        years = 0.5
    if years is None:
        if "年" in s or "annual" in low:
            years = 1
        else:
            return None, None, s
    months = max(int(round(years * 12)), 1)
    return True, months, s


def review_schedule(base, months, today):
    """从 base（上次年检日，没有就用发证日）按周期往后滚：
    返回 (下次年检日, 剩余天数, 上一个应检日)"""
    if base is None or not months:
        return None, None, None
    d = add_months(base, months)
    guard = 0
    while d < today and guard < 500:
        d = add_months(d, months)
        guard += 1
    return d, (d - today).days, add_months(d, -months)


def classify(name, given):
    s = str(given or "").strip()
    if s:
        return s
    t = str(name or "").upper()
    for label, keys in TYPE_RULES:
        if any(k.upper() in t for k in keys):
            return label
    return "其他"


# ---------- 解析 ----------

def parse_rows(rows, hrow, cols):
    recs = []
    for i, r in enumerate(rows[hrow + 1:], hrow + 2):
        if not any(str(x).strip() for x in r if x is not None):
            continue
        joined = "".join(str(x) for x in r if x is not None)
        if any(t in joined for t in ("合计", "小计", "总计")) and not str(
                (r[cols["name"]] if "name" in cols and cols["name"] < len(r) else "") or "").strip():
            continue

        def get(role):
            j = cols.get(role)
            return r[j] if j is not None and j < len(r) else None

        rec = {"row": i}
        for role in ROLE_ORDER:
            rec[role] = str(get(role) or "").strip()
        rec["issued_d"] = parse_date(get("issued"))
        rec["lastreview_d"] = parse_date(get("lastreview"))
        raw_exp = get("expiry")
        rec["expiry_raw"] = str(raw_exp or "").strip()
        low = rec["expiry_raw"].lower().replace(" ", "")
        rec["long_term"] = bool(low) and (low in [x.lower() for x in LONG_TERM] or "长期" in low)
        rec["expiry_d"] = None if rec["long_term"] else parse_date(raw_exp)
        rec["type"] = classify(rec["name"], rec["type"])
        recs.append(rec)
    return recs


# ---------- 算数 ----------

def enrich(rec, today):
    d = dict(rec)
    d["has_expiry"] = d["expiry_d"] is not None
    d["left"] = (d["expiry_d"] - today).days if d["has_expiry"] else None
    d["status"] = status_of(d["left"], d["has_expiry"])
    need, months, raw = parse_cycle(d["annual"])
    d["cycle_need"] = need
    d["cycle_months"] = months
    d["cycle_raw"] = raw or d["annual"]
    if need and months:
        base = d["lastreview_d"] or d["issued_d"]
        d["review"], d["review_left"], prev = review_schedule(base, months, today)
        # 记了上次年检日的，两个应检日之间漏掉的那个就是逾期
        if d["lastreview_d"] and prev and prev > d["lastreview_d"] and prev <= today:
            d["review_late"] = True
            d["late_due"] = prev
            d["late_days"] = (today - prev).days
        else:
            d["review_late"] = False
            d["late_due"] = None
            d["late_days"] = 0
    else:
        d["review"], d["review_left"] = None, None
        d["review_late"], d["late_due"], d["late_days"] = False, None, 0
    d["overdue_days"] = -d["left"] if d["left"] is not None and d["left"] < 0 else None
    return d


def validate(items, cols, today):
    prob = []

    def add(lv, it, what, fix):
        prob.append((lv, it["name"] or "（没写名称）", it["row"], what, fix))

    for it in items:
        # 有效期早于发证日
        if it["issued_d"] and it["expiry_d"] and it["expiry_d"] < it["issued_d"]:
            add("✘", it, f"有效期至 {fmt_d(it['expiry_d'])} 早于发证日 {fmt_d(it['issued_d'])}，"
                          f"差了 {(it['issued_d'] - it['expiry_d']).days} 天",
                "八成是年份或月份填错了：对着证照原件改；确实是补办/换证的，"
                "把发证日改成本次发证日期，有效期按证照上的写")
        # 日期格式
        for role, label in (("issued", "发证日"), ("expiry", "有效期至"), ("lastreview", "上次年检日")):
            raw = str(it.get(role) or "").strip()
            if not raw:
                continue
            parsed = it["issued_d"] if role == "issued" else (
                it["expiry_d"] if role == "expiry" else it["lastreview_d"])
            if role == "expiry" and it["long_term"]:
                continue
            if parsed is None:
                add("✘", it, f"{label}「{raw}」认不出",
                    "改成 2027-03-01 / 2027/3/1 / 2027年3月1日 都行；"
                    "只写「2027年3月」没有具体日期认不出；长期有效的写「长期有效」")
        if not str(it.get("expiry") or "").strip():
            add("·", it, "没填有效期至", "长期有效的写「长期有效」；有期限的补上到期日，"
                                        "不然到期提醒和续办清单里不会有这一张")
        # 编号重复
        no = norm(it["no"])
        if no and len(no) >= 3:
            same = [x for x in items if norm(x["no"]) == no and x["row"] != it["row"]]
            if same:
                add("✘", it, f"编号「{it['no']}」和第 "
                              f"{'、'.join(str(x['row']) for x in same)} 行重复",
                    "同一张证照只登记一次；一证多地址的，把副本编号写全（带「-1」「-2」）")
        # 缺主体 / 缺保管人
        if not it["holder"]:
            add("✘", it, "没填持有人/主体", "补上持证的营业执照主体全称：按主体汇总、续办找谁都要用它")
        if not it["keeper"]:
            add("⚠", it, "没填保管人", "补上谁负责这张证照：到期前谁去办、原件在谁手上，要落到人")
        # 年检
        if it["cycle_need"] and it["issued_d"] is None and it["lastreview_d"] is None:
            add("⚠", it, "写了要年检，但发证日和上次年检日都没填", "补上发证日或上次年检日，"
                "不然算不出下一次年检是哪天")
        if it["cycle_need"] is False and it["expiry_d"] and it["left"] is not None and it["left"] < 90:
            add("·", it, "写了不年检，但 90 天内要到期", "确认是不是真的不用年检：有的证照年检停了、"
                                                          "延续照办，别把「不年检」当成「不用管」")
        if it["review_late"]:
            add("⚠", it, f"年检逾期：应于 {fmt_d(it['late_due'])} 完成年检，已过 {it['late_days']} 天"
                          f"（下次年检 {fmt_d(it['review'])}）",
                "赶紧补办年检并留好回执；逾期未年检有的会被列入经营异常名录，"
                "影响了招投标和资质延续")
        # 缺发证机关
        if not it["issuer"]:
            add("·", it, "没填发证机关", "补上：续办清单里「找谁」直接用它，省得到处问")
        if not it["scan"]:
            add("·", it, "没有扫描件文件名", "把证照扫描件按「主体_证照名_到期日」命名后登记，"
                                             "换人接手时不用翻柜子")
    return prob


# ---------- 续办 ----------

def load_template(path):
    if not path:
        return {}
    f = hk.need_file(path, ".json")
    try:
        data = json.loads(hk.read_text(f))
    except (ValueError, OSError) as e:
        raise hk.UserError(f"模板 {f.name} 读不了：{e}；要 JSON，形如 "
                           '{"营业执照": {"办什么": "…", "找谁": "…", "材料": ["…"]}}')
    if not isinstance(data, dict):
        raise hk.UserError("模板最外层要是对象（{}），键写证照类型或证照名称")
    for k, v in data.items():
        if not isinstance(v, dict):
            raise hk.UserError(f"模板里的「{k}」要是对象：{{\"办什么\": \"…\", \"找谁\": \"…\", \"材料\": [\"…\"]}}")
    return data


def plan_of(it, tpl):
    """按证照名称 → 类型 → 其他 的顺序取模板，用户模板优先于内置模板"""
    base = dict(TEMPLATES.get(it["type"], TEMPLATES["其他"]))
    base = {k: (list(v) if isinstance(v, list) else v) for k, v in base.items()}
    for key in (it["name"], it["type"]):
        if key and key in tpl:
            for k, v in tpl[key].items():
                base[k] = list(v) if isinstance(v, list) else v
    if it["issuer"]:
        base["找谁"] = f"{base.get('找谁', '原发证机关')}；本证发证机关：{it['issuer']}"
    return base


def urgency(it):
    if it["left"] is None:
        return 5000
    return it["left"]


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

def ledger_xlsx(out, items, prob, today, meta, tpl=None):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    tpl = tpl or {}

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    orange = PatternFill("solid", fgColor="FCD5B4")
    grey = PatternFill("solid", fgColor="EDEDED")
    wb = Workbook()

    cnt = {s: sum(1 for d in items if d["status"] == s) for s in STATUS_ORDER}
    holders = {d["holder"] for d in items if d["holder"]}
    types = {d["type"] for d in items if d["type"]}
    late = [d for d in items if d["review_late"]]

    def fill_for(status):
        return {"已过期": red, "30 天内到期": orange, "90 天内到期": yellow,
                "无到期日": grey}.get(status)

    # 一、台账
    ws = wb.active
    ws.title = "台账"
    ws["A1"] = f"证照资质台账（基准日 {today.isoformat()}）"
    ws["A1"].font = Font(bold=True, size=13)
    lines = [
        f"共 {len(items)} 张：正常 {cnt['正常']}、90 天内到期 {cnt['90 天内到期']}、"
        f"30 天内到期 {cnt['30 天内到期']}、已过期 {cnt['已过期']}、无到期日 {cnt['无到期日']}",
        f"主体 {len(holders)} 个、类型 {len(types)} 类；年检逾期 {len(late)} 张",
        "状态口径：剩余天数 = 有效期至 − 基准日；0–30 天「30 天内到期」、31–90 天「90 天内到期」、"
        "小于 0「已过期」。",
    ]
    if meta:
        lines += list(meta)
    for i, t in enumerate(lines, 2):
        ws.cell(i, 1, t)
    hrow = 2 + len(lines) + 1
    head = ["序号", "证照名称", "类型", "编号", "持有人/主体", "发证机关", "发证日", "有效期至",
            "剩余天数", "状态", "年检要求", "上次年检", "下次年检", "年检剩余", "保管人", "扫描件", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(hrow, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.freeze_panes = ws.cell(hrow + 1, 3)
    widths = [5, 30, 11, 22, 26, 26, 12, 12, 9, 12, 12, 12, 12, 9, 10, 22, 26]
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    for r, d in enumerate(items, hrow + 1):
        vals = [r - hrow, d["name"], d["type"], d["no"], d["holder"], d["issuer"],
                d["issued_d"], d["expiry_d"] if d["has_expiry"] else (d["expiry_raw"] or ""),
                d["left"], d["status"],
                d["cycle_raw"] or "—", d["lastreview_d"], d["review"], d["review_left"],
                d["keeper"], d["scan"], d["note"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            if j in (7, 8, 12, 13):
                c.number_format = "yyyy-mm-dd"
            elif j in (9, 14):
                c.number_format = "0"
            if j in (1, 9, 10, 14):
                c.alignment = Alignment(horizontal="center")
        f = fill_for(d["status"])
        if f:
            for j in (8, 9, 10):
                ws.cell(r, j).fill = f
        if d["review_late"]:
            ws.cell(r, 13).fill = red
            ws.cell(r, 14).fill = red

    # 二、到期清单
    ws2 = wb.create_sheet("到期清单")
    due = sorted([d for d in items if is_due(d)],
                 key=lambda x: (urgency(x), x["name"]))
    ws2["A1"] = f"到期清单（已过期 + 90 天内到期，共 {len(due)} 张，按到期日排）"
    ws2["A1"].font = Font(bold=True, size=12)
    head = ["序号", "证照名称", "类型", "持有人/主体", "有效期至", "剩余天数", "状态",
            "办什么", "找谁", "保管人", "扫描件"]
    for j, h in enumerate(head, 1):
        c = ws2.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws2.freeze_panes = "C4"
    for j, w in enumerate([5, 30, 11, 24, 12, 9, 13, 52, 40, 10, 22], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    for r, d in enumerate(due, 4):
        p = plan_of(d, tpl)
        vals = [r - 3, d["name"], d["type"], d["holder"], d["expiry_d"], d["left"], d["status"],
                p.get("办什么", ""), p.get("找谁", ""), d["keeper"], d["scan"]]
        for j, v in enumerate(vals, 1):
            c = ws2.cell(r, j, v)
            c.alignment = Alignment(vertical="top", wrap_text=(j in (8, 9)))
            if j == 5:
                c.number_format = "yyyy-mm-dd"
            elif j == 6:
                c.number_format = "0"
        f = fill_for(d["status"])
        if f:
            for j in (5, 6, 7):
                ws2.cell(r, j).fill = f
    if not due:
        ws2.cell(4, 1, "·")
        ws2.cell(4, 2, "90 天内没有到期的")

    # 三、按主体汇总
    ws3 = wb.create_sheet("按主体汇总")
    ws3["A1"] = f"按主体和类型汇总（基准日 {today.isoformat()}）"
    ws3["A1"].font = Font(bold=True, size=12)

    def block(start, title, groups, head, width_hint):
        ws3.cell(start, 1, title).font = Font(bold=True, size=11)
        for j, h in enumerate(head, 1):
            c = ws3.cell(start + 1, j, h)
            c.font = Font(bold=True)
            c.fill = head_fill
            c.alignment = Alignment(horizontal="center", wrap_text=True)
        r = start + 2
        for label, rows_ in groups:
            cnt_s = {s: sum(1 for d in rows_ if d["status"] == s) for s in STATUS_ORDER}
            recent = min([d["expiry_d"] for d in rows_ if d["expiry_d"]], default=None)
            vals = [label or "（没填主体）", len(rows_), cnt_s["正常"],
                    cnt_s["90 天内到期"] + cnt_s["30 天内到期"], cnt_s["30 天内到期"],
                    cnt_s["已过期"], cnt_s["无到期日"], recent]
            for j, v in enumerate(vals, 1):
                c = ws3.cell(r, j, v)
                if j == 8:
                    c.number_format = "yyyy-mm-dd"
                elif j in (2, 3, 4, 5, 6, 7):
                    c.alignment = Alignment(horizontal="center")
            if vals[5]:
                ws3.cell(r, 6).fill = red
            elif vals[4]:
                ws3.cell(r, 5).fill = orange
            elif vals[3]:
                ws3.cell(r, 4).fill = yellow
            r += 1
        ws3.cell(r, 1, "合计").font = Font(bold=True)
        ws3.cell(r, 2, sum(len(x) for _, x in groups)).font = Font(bold=True)
        for j, w in enumerate(width_hint, 1):
            ws3.column_dimensions[get_column_letter(j)].width = max(
                ws3.column_dimensions[get_column_letter(j)].width or 0, w)
        return r + 2

    by_h = {}
    for d in items:
        by_h.setdefault(d["holder"], []).append(d)
    by_t = {}
    for d in items:
        by_t.setdefault(d["type"], []).append(d)
    g_h = sorted(((k, v) for k, v in by_h.items()), key=lambda kv: (kv[0] == "", kv[0]))
    g_t = sorted(((k, v) for k, v in by_t.items()), key=lambda kv: (-len(kv[1]), kv[0]))
    head = ["主体", "证照数", "正常", "即将到期", "其中 30 天内", "已过期", "无到期日", "最近到期日"]
    nxt = block(3, f"一、按主体（{len(by_h)} 个）", g_h, head, [26, 8, 8, 10, 12, 8, 9, 13])
    head2 = ["类型", "证照数", "正常", "即将到期", "其中 30 天内", "已过期", "无到期日", "最近到期日"]
    block(nxt, f"二、按类型（{len(by_t)} 类）", g_t, head2, [16, 8, 8, 10, 12, 8, 9, 13])
    ws3.cell(nxt, 1, "即将到期 = 90 天内到期 + 30 天内到期；已过期单独一列，不重复计。").font = Font(italic=True)

    # 四、已过期
    ws4 = wb.create_sheet("已过期")
    exp = sorted([d for d in items if d["status"] == "已过期"], key=lambda x: urgency(x))
    ws4["A1"] = f"已过期（{len(exp)} 张，按过期天数排）"
    ws4["A1"].font = Font(bold=True, size=12)
    head = ["序号", "证照名称", "类型", "持有人/主体", "有效期至", "已过期天数",
            "发证机关", "保管人", "扫描件", "建议动作"]
    for j, h in enumerate(head, 1):
        c = ws4.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    for j, w in enumerate([5, 30, 11, 24, 12, 11, 26, 10, 22, 44], 1):
        ws4.column_dimensions[get_column_letter(j)].width = w
    for r, d in enumerate(exp, 4):
        act = ("不能再用这张证照办业务：先确认是不是已经换证（换了就把台账改成新证），"
               "没换的立刻联系发证机关补办，必要时先停相关业务")
        vals = [r - 3, d["name"], d["type"], d["holder"], d["expiry_d"], d["overdue_days"],
                d["issuer"], d["keeper"], d["scan"], act]
        for j, v in enumerate(vals, 1):
            c = ws4.cell(r, j, v)
            c.alignment = Alignment(vertical="top", wrap_text=(j == 10))
            if j == 5:
                c.number_format = "yyyy-mm-dd"
            elif j == 6:
                c.number_format = "0"
        for j in (5, 6):
            ws4.cell(r, j).fill = red
    if not exp:
        ws4.cell(4, 1, "·")
        ws4.cell(4, 2, "没有已过期的证照")

    wb.save(str(out))


# ---------- 日历 ----------

def ics_esc(s):
    return (str(s).replace("\\", "\\\\").replace(";", "\\;").replace(",", "\\,")
            .replace("\r\n", "\\n").replace("\n", "\\n"))


def ics_fold(line):
    """按 75 字节折行（UTF-8 一个汉字 3 字节），续行以一个空格开头；折行后每行 ≤74 字节"""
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


def ics_uid(name, no, d):
    raw = f"{name}|{no}|{d.isoformat()}"
    return hashlib.md5(raw.encode("utf-8")).hexdigest()[:24] + "@hopkit"


def write_ics(out, events):
    stamp = datetime.now().strftime("%Y%m%dT%H%M%SZ")
    lines = ["BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//Hopkit//证照到期提醒//CN",
             "CALSCALE:GREGORIAN", "METHOD:PUBLISH", "X-WR-CALNAME:证照到期提醒"]
    for ev in events:
        d = ev["date"]
        lines += [
            "BEGIN:VEVENT",
            f"UID:{ics_uid(ev['it']['name'], ev['it']['no'], d)}",
            f"DTSTAMP:{stamp}",
            f"DTSTART;VALUE=DATE:{d.strftime('%Y%m%d')}",
            f"DTEND;VALUE=DATE:{(d + timedelta(days=1)).strftime('%Y%m%d')}",
            f"SUMMARY:{ics_esc(ev['summary'])}",
            f"DESCRIPTION:{ics_esc(ev['desc'])}",
            "CATEGORIES:证照到期",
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


def build_events(items, today, tpl):
    """到期前 90/30/7 天各一条；已经进了提醒窗口的，提醒日落在今天，一条就够，别重复"""
    ev = []
    for it in items:
        if not it["has_expiry"]:
            continue
        left = it["left"]
        if left is None or left < 0:
            continue
        p = plan_of(it, tpl)
        made = 0
        for r in REMIND:
            rd = it["expiry_d"] - timedelta(days=r)
            if rd < today:
                continue
            made += 1
            ev.append({
                "it": it, "date": rd, "label": f"提前 {r} 天",
                "summary": f"证照到期提醒（提前 {r} 天）：{it['name']}",
                "desc": (f"{it['holder'] or '主体没填'}｜{it['name']}（{it['type']}），"
                         f"{fmt_d(it['expiry_d'])} 到期，还剩 {left} 天。"
                         f"办什么：{p.get('办什么', '')}；找谁：{p.get('找谁', '')}；"
                         f"保管人：{it['keeper'] or '没填'}。"),
            })
        if not made:
            ev.append({
                "it": it, "date": today, "label": "已进入提醒窗口",
                "summary": f"证照到期提醒：{it['name']}（还剩 {left} 天）",
                "desc": (f"{it['holder'] or '主体没填'}｜{it['name']}（{it['type']}），"
                         f"{fmt_d(it['expiry_d'])} 到期，还剩 {left} 天，已经进入提醒窗口。"
                         f"办什么：{p.get('办什么', '')}；找谁：{p.get('找谁', '')}；"
                         f"保管人：{it['keeper'] or '没填'}。"),
            })
    ev.sort(key=lambda x: (x["date"], x["it"]["name"]))
    return ev


# ---------- Markdown ----------

def md_cell(s):
    return str(s or "").replace("|", "\\|").replace("\n", " ")


def renewal_md(out, items, prob, today, tpl, src):
    cnt = {s: sum(1 for d in items if d["status"] == s) for s in STATUS_ORDER}
    due = sorted([d for d in items if is_due(d)], key=lambda x: (urgency(x), x["name"]))
    expired = [d for d in due if d["status"] == "已过期"]
    soon30 = [d for d in due if d["status"] == "30 天内到期"]
    soon90 = [d for d in due if d["status"] == "90 天内到期"]
    later = sorted([d for d in items if d["status"] == "正常"],
                   key=lambda x: (urgency(x), x["name"]))
    late = [d for d in items if d["review_late"]]
    bad = [p for p in prob if p[0] == "✘"]
    warn = [p for p in prob if p[0] == "⚠"]

    L = [f"# 证照续办清单（基准日 {today.isoformat()}）", "",
         f"数据来源：{src}。共 {len(items)} 张证照：正常 {cnt['正常']}、"
         f"90 天内到期 {cnt['90 天内到期']}、30 天内到期 {cnt['30 天内到期']}、"
         f"已过期 {cnt['已过期']}、无到期日 {cnt['无到期日']}。", ""]

    if expired or soon30:
        L += ["## 一、马上办（已过期 / 30 天内到期）", ""]
        for n, d in enumerate(expired + soon30, 1):
            L += item_md(n, d, tpl)
    if soon90:
        L += ["## 二、90 天内办（提前约 30 天启动最稳）", ""]
        for n, d in enumerate(soon90, len(expired + soon30) + 1):
            L += item_md(n, d, tpl)
    if late:
        L += ["## 三、年检要补", ""]
        for d in sorted(late, key=lambda x: -x["late_days"]):
            L.append(f"- **{d['name']}**（{d['holder'] or '主体没填'}）：应于 {fmt_d(d['late_due'])} "
                     f"完成年检，已过 {d['late_days']} 天；下次年检 {fmt_d(d['review'])}；"
                     f"年检要求：{d['cycle_raw']}")
        L.append("")
    if later:
        L += ["## 四、还早，先记着（90 天以上）", ""]
        for d in later[:15]:
            L.append(f"- {d['name']}（{d['holder'] or '主体没填'}）：{fmt_d(d['expiry_d'])} 到期，"
                     f"还剩 {d['left']} 天")
        if len(later) > 15:
            L.append(f"- 还有 {len(later) - 15} 张，见台账 Excel「台账」页")
        L.append("")

    # 材料汇总：按类型合并，同类证照材料一样，发证机关逐个列出来
    mats = {}
    for d in due + late:
        p = plan_of(d, tpl)
        key = d["type"]
        mats.setdefault(key, {"names": [], "mats": [], "who": [], "what": p.get("办什么", "")})
        if d["name"] not in mats[key]["names"]:
            mats[key]["names"].append(d["name"])
        who = d["issuer"] or p.get("找谁", "")
        if who and who not in mats[key]["who"]:
            mats[key]["who"].append(who)
        for m in p.get("材料", []):
            if m not in mats[key]["mats"]:
                mats[key]["mats"].append(m)
    if mats:
        L += ["## 五、材料清单汇总（同类证照合并，按类型去重）", "",
              "| 类型 | 涉及证照 | 找谁 | 要什么材料 |", "|---|---|---|---|"]
        for t, v in sorted(mats.items(), key=lambda kv: (-len(kv[1]["names"]), kv[0])):
            L.append(f"| {md_cell(t)} | {md_cell('、'.join(v['names']))} | "
                     f"{md_cell('；'.join(v['who']))} | {md_cell('；'.join(v['mats']))} |")
        L.append("")

    L += ["## 六、口径和注意", "",
          "- 剩余天数 = 有效期至 − 基准日。0–30 天算「30 天内到期」，31–90 天算「90 天内到期」，"
          "小于 0 算「已过期」；没有有效期的算「无到期日」。",
          "- 年检日从「上次年检日」按「年检要求」里的周期往后滚；没填上次年检日的，从发证日起算，"
          "只提醒、不判逾期。填了上次年检日又漏了一期的，标成逾期。只写「有」的按每年一次算。",
          f"- 「办什么 / 找谁 / 材料」先用内置模板（按类型），想改成自己公司的说法，"
          f"写一个 JSON 用 --template 传进来，按证照名称或类型覆盖。",
          "- 台账是管理参考，不是法律意见：证照要不要延续、能不能先办后补，以发证机关的通知为准；"
          "已过期的先停相关业务再补办。"]
    if bad:
        L.append(f"- 表里还有 {len(bad)} 条必须改的数据问题（编号重复、日期倒挂、缺主体等），"
                 f"先跑 check 改掉，续办清单里的日期才可信。")
    if warn:
        L.append(f"- 另有 {len(warn)} 条要留意（年检逾期、缺保管人等），见 check 的输出。")
    L.append("")
    out.write_text("\n".join(L), encoding="utf-8")


def item_md(n, d, tpl):
    p = plan_of(d, tpl)
    if d["status"] == "已过期":
        head = f"### {n}. {d['name']}（{d['holder'] or '主体没填'}）｜{fmt_d(d['expiry_d'])} 到期｜已过期 {d['overdue_days']} 天"
    else:
        head = f"### {n}. {d['name']}（{d['holder'] or '主体没填'}）｜{fmt_d(d['expiry_d'])} 到期｜还剩 {d['left']} 天"
    L = [head,
         f"- 办什么：{p.get('办什么', '')}",
         f"- 找谁：{p.get('找谁', '')}",
         "- 要什么材料："]
    mats = p.get("材料", [])
    if mats:
        for m in mats:
            L.append(f"  - {m}")
    else:
        L.append("  - （模板里没写材料，按发证机关的申请须知准备）")
    L.append(f"- 保管人：{d['keeper'] or '没填'}；扫描件：{d['scan'] or '没登记'}；编号：{d['no'] or '—'}")
    if d["cycle_need"]:
        extra = (f"；年检逾期 {d['late_days']} 天（应于 {fmt_d(d['late_due'])} 前完成）"
                 if d["review_late"] else "")
        L.append(f"- 年检：{d['cycle_raw']}；下次年检 "
                 f"{fmt_d(d['review']) or '算不出（缺发证日和上次年检日）'}{extra}")
    L.append("")
    return L


# ---------- 命令 ----------

def base_date(a):
    if getattr(a, "today", None):
        d = parse_date(a.today)
        if d is None:
            raise hk.UserError("--today 要写成 2026-12-05 这样")
        return d
    return date.today()


def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    rows, sheet = read_rows(f, getattr(a, "sheet", None))
    hrow, cols = find_header(rows)
    if hrow is None or "name" not in cols:
        raise hk.UserError("没认出「证照名称」列：表头写上 证照名称 / 名称 / 证书名称，"
                           "表头放在前几行，别合并单元格")
    recs = parse_rows(rows, hrow, cols)
    if not recs:
        raise hk.UserError("表头认出来了，但一张证照也没读到：检查是不是表头下面就开始空着")
    today = base_date(a)
    items = [enrich(r, today) for r in recs]
    items.sort(key=lambda d: (urgency(d), d["name"]))
    prob = validate(items, cols, today)
    return f, sheet, cols, items, prob, today


def cmd_ledger(a):
    f, sheet, cols, items, prob, today = load(a)
    tpl = load_template(a.template)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(out_dir / "证照资质台账.xlsx")
    md = hk.new_path(out_dir / "续办清单.md")
    ics = hk.new_path(out_dir / "到期提醒.ics")

    src = f"{f.name}（工作表「{sheet}」）"
    meta = [f"数据来源：{src}，按 {today.isoformat()} 算好；表改过之后要重新跑。"]
    ledger_xlsx(xls, items, prob, today, meta, tpl)
    renewal_md(md, items, prob, today, tpl, src)
    events = build_events(items, today, tpl)
    write_ics(ics, events)

    cnt = {s: sum(1 for d in items if d["status"] == s) for s in STATUS_ORDER}
    due = [d for d in items if is_due(d)]
    late = [d for d in items if d["review_late"]]
    bad = [p for p in prob if p[0] == "✘"]

    print(f"读表：{f.name}（工作表「{sheet}」）　{len(items)} 张证照")
    print(f"基准日 {today.isoformat()}　到期提醒：提前 {'/'.join(str(r) for r in REMIND)} 天")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(ROLE_NAME[r] for r in ROLE_ORDER if r in cols))

    print(f"\n一、到期（已过期 {cnt['已过期']}，30 天内 {cnt['30 天内到期']}，"
          f"90 天内 {cnt['90 天内到期']}，无到期日 {cnt['无到期日']}）")
    rows = [[d["name"], d["type"], d["holder"] or "—",
             fmt_d(d["expiry_d"]) if d["has_expiry"] else (d["expiry_raw"] or "长期"),
             d["left"] if d["left"] is not None else "—", d["status"]]
            for d in due[:12]]
    if rows:
        print_table(["证照", "类型", "主体", "到期日", "剩余", "状态"], rows)
        if len(due) > 12:
            print(f"  （还有 {len(due) - 12} 张，见到期清单页）")
    else:
        print("  90 天内没有到期的。")

    print(f"\n二、按主体（{len({d['holder'] for d in items if d['holder']})} 个有名字的"
          f"{'，另有 1 个没填' if any(not d['holder'] for d in items) else ''}）")
    by_h = {}
    for d in items:
        by_h.setdefault(d["holder"], []).append(d)
    rows = []
    for h, ds in sorted(by_h.items(), key=lambda kv: (kv[0] == "", kv[0])):
        c = {s: sum(1 for d in ds if d["status"] == s) for s in STATUS_ORDER}
        rows.append([h or "（没填）", len(ds), c["正常"], c["90 天内到期"] + c["30 天内到期"],
                     c["已过期"], c["无到期日"]])
    print_table(["主体", "证照", "正常", "即将到期", "已过期", "无到期日"], rows)

    near = [d for d in items if d["review"] and d["review_left"] is not None
            and 0 <= d["review_left"] <= 60]
    print(f"\n三、年检（需年检 {sum(1 for d in items if d['cycle_need'])} 张，"
          f"逾期 {len(late)} 张，60 天内 {len(near)} 张）")
    for d in sorted(late, key=lambda x: -x["late_days"])[:5]:
        print(f"  · {d['name']}：应于 {fmt_d(d['late_due'])} 年检，已过 {d['late_days']} 天")
    for d in sorted(near, key=lambda x: x["review_left"])[:5]:
        print(f"  · {d['name']}：下次年检 {fmt_d(d['review'])}，还剩 {d['review_left']} 天")

    print(f"\n四、数据检查：✘ {len(bad)} 条，⚠ {sum(1 for p in prob if p[0] == '⚠')} 条"
          + ("（先跑 check 看怎么改）" if bad else ""))

    print("\n已生成：")
    print(f"  {xls}")
    print("    4 张表：台账（一行一张，剩余天数/状态/年检）、到期清单（已过期 + 90 天内，"
          "带办什么和找谁）、按主体汇总（按主体和类型两块）、已过期")
    print(f"  {md}")
    print("    按到期日排的续办清单：办什么、找谁、要什么材料，附材料清单汇总和口径")
    print(f"  {ics}")
    print(f"    {len(events)} 条日历：到期前 {'/'.join(str(r) for r in REMIND)} 天各一条；"
          "已经进入提醒窗口的落在今天")
    print("\n提醒：日历只放今天和以后的；已过期的在台账和续办清单里。"
          "台账是管理参考，具体以证照原件和发证机关要求为准。")
    return 0


def cmd_check(a):
    f, sheet, cols, items, prob, today = load(a)
    bad = [p for p in prob if p[0] == "✘"]
    warn = [p for p in prob if p[0] == "⚠"]
    info = [p for p in prob if p[0] == "·"]

    print(f"证照数据检查：{f.name}（工作表「{sheet}」）　{len(items)} 张　基准日 {today.isoformat()}")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(ROLE_NAME[r] for r in ROLE_ORDER if r in cols))
    for role in ("name", "holder", "expiry"):
        if role not in cols:
            print(f"  ✘ 缺列：{ROLE_NAME[role]}")
    print()

    def dump(items_, tag, head):
        if not items_:
            print(f"{tag} {head}（0）")
            return
        print(f"{tag} {head}（{len(items_)}）")
        for i, (lv, nm, rn, what, fix) in enumerate(items_, 1):
            print(f"  {i}. {nm}（第 {rn} 行）　{what}")
            print(f"     怎么改：{fix}")

    dump(bad, "✘", "必须改：不改的话到期日和续办安排都不可信")
    print()
    dump(warn, "⚠", "留意：合规和责任上的窟窿")
    print()
    dump(info, "·", "看情况：提醒一下，不算错")

    print(f"\n合计：{len(items)} 张，✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
    if bad:
        print("先把 ✘ 改掉，再跑 ledger；不然台账里的剩余天数和续办清单会带着错。")
    else:
        print("✘ 没有；可以跑 ledger 出台账、续办清单和日历。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    today = base_date(a)

    def dt(days=0, months=0):
        return add_months(today, months) + timedelta(days=days)

    def y(days):
        """按天给日期，只在示例里用"""
        return today + timedelta(days=days)

    rows = [
        ["营业执照", "营业执照（总部）", "91310115MA1K3X2Y7B", "上海示例科技有限公司",
         "上海市市场监督管理局", y(-2920), y(86), "每年", y(-180), "王建国", "zz_营业执照_总部.pdf"],
        ["营业执照", "营业执照（苏州分公司）", "91320594MA1YQ8P42N", "上海示例科技有限公司苏州分公司",
         "苏州工业园区市场监督管理局", y(-1100), y(320), "每年", y(-300), "王建国", "zz_营业执照_苏州.pdf"],
        ["许可证", "食品经营许可证", "JY23101150012345", "上海示例科技有限公司",
         "上海市浦东新区市场监督管理局", y(-1800), y(18), "每 5 年", None, "李秀兰", "spjy_食品经营.pdf"],
        ["认证证书", "ISO9001 质量管理体系认证证书", "00122Q31245R0M", "上海示例科技有限公司",
         "中国质量认证中心", y(-705), y(25), "每年", y(-340), "张伟", "iso9001_2026.pdf"],
        ["资质证书", "建筑业企业资质证书（电子与智能化二级）", "D231012345", "上海示例科技有限公司",
         "上海市住房和城乡建设管理委员会", y(-1460), y(-15), "每 3 年", None, "陈静", "zizhi_电子智能化.pdf"],
        ["许可证", "安全生产许可证", "（沪）JZ安许证字〔2024〕012345", "上海示例科技有限公司",
         "上海市应急管理局", y(-400), y(200), "每年", y(-400), "陈静", "aqsc_2024.pdf"],
        ["许可证", "排污许可证", "91310115MA1K3X2Y7B001V", "上海示例科技有限公司",
         "上海市生态环境局", y(-1000), y(0), "每年", y(-200), "周强", "pw_排污许可.pdf"],
        ["备案登记", "进出口货物收发货人备案", "3122260A1B2", "上海示例科技有限公司",
         "上海海关", y(-1500), "长期有效", "无", None, "孙丽", "jk_海关备案.pdf"],
        ["知识产权", "商标注册证（第 9 类）", "第 12345678 号", "上海示例科技有限公司",
         "国家知识产权局", y(-3300), y(2000), "无", None, "孙丽", "sb_第9类.pdf"],
        ["许可证", "医疗器械经营许可证（二类）", "沪浦药监械经营许20240012号", "上海示例科技有限公司",
         "上海市药品监督管理局", y(-500), y(420), "每年", y(-120), "冯雪", "ylqx_二类.pdf"],
        ["资质证书", "高新技术企业证书", "GR202431001234", "上海示例科技有限公司",
         "上海市科学技术委员会", y(-760), y(330), "无", None, "张伟", "gx_2024.pdf"],
        ["认证证书", "ISO14001 环境管理体系认证证书", "00122E31245R0M", "上海示例科技有限公司",
         "中国质量认证中心", y(-800), y(-60), "每年", y(-330), "张伟", "iso14001_2024.pdf"],
        ["备案登记", "软件企业认定证书", "沪RQ-2021-0456", "上海示例科技有限公司",
         "上海市软件行业协会", y(-1900), y(-90), "每年", y(-300), "李秀兰", "rq_2021.pdf"],
        ["许可证", "道路运输经营许可证", "沪交运管许可浦字310115001234号", "上海示例科技有限公司",
         "上海市道路运输管理局", y(-700), y(75), "每年", y(-250), "何军", "dl_运输许可.pdf"],
        ["资质证书", "信息系统安全等级保护备案证明（三级）", "31011599001-20001", "上海示例科技有限公司",
         "上海市公安局网络安全保卫总队", y(-900), y(160), "无", None, "", "djbh_三级.pdf"],
        ["许可证", "人力资源服务许可证", "31011520240056", "上海示例人力资源有限公司",
         "上海市人力资源和社会保障局", y(-600), y(55), "每年", y(-160), "许倩", "rlzy_许可.pdf"],
        # 故意留的问题行
        ["许可证", "食品经营许可证（食堂）", "JY23101150012345", "上海示例科技有限公司",
         "上海市浦东新区市场监督管理局", y(-300), y(900), "每 5 年", None, "李秀兰", "spjy_食堂.pdf"],
        ["认证证书", "ISO45001 职业健康安全认证证书", "00122S31245R0M", "",
         "中国质量认证中心", y(-1000), y(-700), "每年", None, "张伟", "iso45001_2023.pdf"],
        ["资质证书", "安防工程企业资质证书", "AF-2025-0088", "上海示例科技有限公司",
         "中国安全防范产品行业协会", y(120), y(-240), "每 2 年", None, "陈静", "af_2025.pdf"],
        ["许可证", "增值电信业务经营许可证（ICP）", "沪B2-20250123", "上海示例科技有限公司",
         "上海市通信管理局", "2026年7月", y(400), "每年", y(-100), "周强", "icp_2025.pdf"],
        ["许可证", "出版物经营许可证", "沪新出发字第 2025-0678 号", "上海示例科技有限公司",
         "上海市新闻出版局", y(-800), y(610), "每年", None, "", "cb_2025.pdf"],
        ["资质证书", "软件能力成熟度 CMMI3 证书", "CMMI-2024-3388", "上海示例科技有限公司",
         "CMMI 研究院授权评估机构", y(-400), "长期有效", "无", None, "张伟", ""],
    ]

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "证照台账.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "证照台账.xlsx"
    out = hk.new_path(out)

    wb = Workbook()
    ws = wb.active
    ws.title = "证照台账"
    ws["A1"] = "示例证照台账（名称、编号、主体、日期都是编的，只用来试 check / ledger）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["证照类型", "证照名称", "编号", "持有人/主体", "发证机关", "发证日", "有效期至",
            "年检要求", "上次年检日", "保管人", "扫描件文件名"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(rows, 3):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            if j in (6, 7, 9) and isinstance(v, date):
                c.number_format = "yyyy-mm-dd"
    for j, w in enumerate([13, 34, 30, 30, 32, 12, 12, 11, 12, 10, 24], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C3"
    wb.save(str(out))

    print(f"已存：{out}")
    print(f"这份示例有 {len(rows)} 张证照，故意留了几处问题，用来试 check 能不能找出来：")
    print("  1. 食品经营许可证（食堂）编号和总部那张重复")
    print("  2. ISO45001 没填持有人/主体")
    print("  3. 安防工程企业资质：发证日比有效期晚（日期倒挂）")
    print("  4. 增值电信业务许可证：发证日写成「2026年7月」，认不出")
    print("  5. 信息系统安全等级保护备案、出版物许可证：没填保管人")
    print("  6. 安全生产许可证：每年年检，上次年检是 400 天前，年检逾期")
    print(f"\n正常的数据也有：以 {today.isoformat()} 算，有已过期 15 天的、18 天和 25 天内到期的、"
          "86 天后到期的（落在 90 天内），还有长期有效和年检 30 天内到期的。")
    print("\n接着跑：check 证照台账.xlsx　和　ledger 证照台账.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读证照台账、能写到期台账 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    print("日历 .ics 和续办清单 Markdown 是手写的，只用标准库，不需要额外装包。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="ce.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("ledger", help="出到期台账 Excel、续办清单 Markdown 和到期提醒日历")
    c.add_argument("file")
    c.add_argument("--sheet", help="Excel 里第几张表")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c.add_argument("--template", help="续办材料模板（JSON，按类型或证照名称覆盖）")
    c.add_argument("--today", help="按哪天算（默认今天），试数据时用")
    c = s.add_parser("check", help="查证照表：日期、编号重复、缺主体或保管人、年检")
    c.add_argument("file")
    c.add_argument("--sheet")
    c.add_argument("--today", help="按哪天算（默认今天）")
    c = s.add_parser("sample", help="造一份 22 张的示例证照台账，故意留了几处问题")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    c.add_argument("--today", help="按哪天算（默认今天）")
    return hk.run(p, {"ledger": cmd_ledger, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
