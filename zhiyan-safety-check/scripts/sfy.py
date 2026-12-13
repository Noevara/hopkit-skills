"""安全检查与隐患整改：读检查项目表（检查项、类别、依据条款、周期）和检查结果表（检查日期、检查人、
区域、检查项、结果、问题描述、照片文件名），出分类检查表 Word、隐患台账 Excel、整改通知 Word 和
复查提醒日历；不合格项按类别和问题关键词分级（重大/较大/一般），定整改期限、责任部门和复查日期，
标逾期未整改和即将到期复查。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import hashlib
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from pathlib import Path

import hk_route as hk

CATS = ("消防", "用电", "机械", "危化", "作业行为")
CAT_OTHER = "其他"
CAT_ALIAS = {
    "消防": ("消防安全", "防火", "消防设施", "消防管理"),
    "用电": ("电气", "电气安全", "用电安全", "电力", "电气设备"),
    "机械": ("机械设备", "设备安全", "机械安全", "设备"),
    "危化": ("危险化学品", "化学品", "危化品", "危险品", "危化品管理"),
    "作业行为": ("行为", "人员行为", "作业安全", "操作行为", "劳动防护", "作业行为安全"),
}
CAT_MAP = {c: c for c in CATS}
for _c, _als in CAT_ALIAS.items():
    for _a in _als:
        CAT_MAP[_a] = _c
CAT_MAP[CAT_OTHER] = CAT_OTHER
CAT_MAP["其它"] = CAT_OTHER

RESULTS = ("合格", "不合格", "不适用")
RES_ALIAS = {
    "合格": ("合格", "符合", "通过", "ok", "√", "✓"),
    "不合格": ("不合格", "不符合", "不通过", "有问题", "ng", "×", "✗", "x"),
    "不适用": ("不适用", "无此项", "na", "n/a", "/", "—", "–", "不涉及"),
}
RES_MAP = {r: r for r in RESULTS}
for _r, _als in RES_ALIAS.items():
    for _a in _als:
        RES_MAP[_a] = _r

LEVELS = ("重大", "较大", "一般")
LEVEL_DAYS = {"重大": 3, "较大": 7, "一般": 15}

CAT_WEIGHT = {"消防": 3, "危化": 4, "用电": 2, "机械": 2, "作业行为": 2, CAT_OTHER: 1}

HIGH_WORDS = (
    "泄漏", "泄露", "爆炸", "火灾", "中毒", "窒息", "触电", "坍塌", "坠落", "灼伤",
    "无证", "失效", "超期", "未检", "堵塞", "锁闭", "裸露", "缺失", "损坏", "停用",
    "屏蔽", "私拉", "乱接", "漏电", "明火", "超压", "超载", "未接地",
)
MID_WORDS = (
    "未戴", "未穿", "未挂", "缺少", "不规范", "松动", "老化", "脏污", "遮挡", "未张贴",
    "未标识", "记录不全", "未培训", "堆放", "积水", "粉尘", "照明不足", "间距不足", "未锁",
)

ITEM_ALIASES = {
    "item": ("检查项", "检查项目", "检查内容", "项目", "检查点", "条款内容"),
    "cat": ("类别", "检查类别", "分类", "专业", "专业类别", "类别名称"),
    "basis": ("依据条款", "依据", "条款", "标准依据", "规范条款", "检查依据"),
    "cycle": ("周期", "检查周期", "频次", "检查频次"),
}
ITEM_ORDER = ["item", "cat", "basis", "cycle"]

RES_ALIASES = {
    "date": ("检查日期", "日期", "检查时间", "检查日"),
    "inspector": ("检查人", "检查员", "检查人员", "检查人签字"),
    "area": ("区域", "检查区域", "地点", "部位", "车间", "场所", "检查地点"),
    "item": ("检查项", "检查项目", "检查内容", "项目"),
    "result": ("结果", "检查结果", "结论", "检查结论", "判定"),
    "desc": ("问题描述", "问题", "隐患描述", "描述", "存在问题的描述", "情况说明"),
    "photo": ("照片", "照片文件名", "照片文件", "图片", "照片名称", "附件"),
    "dept": ("责任部门", "责任单位", "责任部门/单位", "责任区域部门"),
    "level": ("隐患等级", "等级", "级别", "隐患级别"),
    "days": ("整改期限", "整改天数", "期限", "整改限期"),
}
RES_ORDER = ["date", "inspector", "area", "item", "result", "desc", "photo", "dept", "level", "days"]

RES_NAME = {
    "date": "检查日期", "inspector": "检查人", "area": "区域", "item": "检查项", "result": "结果",
    "desc": "问题描述", "photo": "照片", "dept": "责任部门", "level": "隐患等级", "days": "整改期限",
}
ITEM_NAME = {"item": "检查项", "cat": "类别", "basis": "依据条款", "cycle": "周期"}

EXCLUDE = ("合计", "小计", "总计", "备注", "说明", "序号", "编号")

CAT_TITLE = {
    "消防": "消防安全", "用电": "用电安全", "机械": "机械设备", "危化": "危险化学品",
    "作业行为": "作业行为", CAT_OTHER: "其他",
}

LEVEL_ADVICE = {
    "重大": ("立即采取措施：能停的停、能隔离的隔离，设警示标志并安排专人看守；{days} 天内完成整改"
             "并书面回复，未复查合格不得恢复作业。"),
    "较大": ("{days} 天内完成整改；整改期间落实临时防护措施，完成前加强巡查，整改结果书面回复。"),
    "一般": ("{days} 天内完成整改，可结合日常维护一并处理；完成后在隐患台账上闭环并留存照片。"),
}

CAT_ADVICE = {
    "消防": "对照消防设施台账检查灭火器、消火栓、疏散指示和应急照明，整改后拍照留档。",
    "用电": "整改前先断电挂牌，由持证电工操作，禁止带电作业和临时私拉乱接。",
    "机械": "停机挂牌后检修，防护装置复位并试运行确认联锁有效，再交回使用。",
    "危化": "按危化品管理制度登记出入库，做好通风、防泄漏和个体防护，废液按危废处置。",
    "作业行为": "现场纠正并记录，班前会强调，纳入当期安全培训；屡犯的按考核办法处理。",
}


# ---------- 表头 ----------

def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s\u00a0]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def detect_columns(headers, aliases, order, exclude=EXCLUDE):
    """先精确匹配，再按最长别名包含匹配"""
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
            if i in used or not h or any(t in h for t in exclude):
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


def find_header(rows, aliases, order, keys):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, aliases, order)
        score = len(cols) + 3 * sum(1 for k in keys if k in cols)
        if score > best[0]:
            best = (score, i, cols)
    return best[1], best[2]


def read_csv(f):
    text = hk.read_text(f)
    head = text[:4000]
    delim = "\t" if head.count("\t") > head.count(",") else ","
    import csv
    import io
    return [list(r) for r in csv.reader(io.StringIO(text), delimiter=delim)]


# ---------- 日期 ----------

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)

EXCEL_EPOCH = date(1899, 12, 30)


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


def to_int(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return int(v)
    s = str(v).strip()
    m = re.fullmatch(r"(\d+)\s*天?", s)
    return int(m.group(1)) if m else None


def fmt_d(d):
    return "" if d is None else d.isoformat()


def norm_cat(raw):
    s = str(raw or "").strip()
    if not s:
        return ""
    return CAT_MAP.get(s) or CAT_MAP.get(norm(s), "")


def norm_result(raw):
    s = str(raw or "").strip().lower().replace(" ", "")
    if not s:
        return ""
    return RES_MAP.get(s, "")


# ---------- 读两张表 ----------

def load_table(f, sheet, aliases, order, keys):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet；Excel 才需要指定表名")
        rows = read_csv(f)
        hrow, cols = find_header(rows, aliases, order, keys)
        return rows, "CSV", hrow, cols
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
            hrow, cols = find_header(rows, aliases, order, keys)
            if hrow is None:
                continue
            score = len(cols) + 3 * sum(1 for k in keys if k in cols)
            if best is None or score > best[0]:
                best = (score, name, rows, hrow, cols)
        if best is None:
            raise hk.UserError(f"这个 Excel 是空的：{f.name}")
        return best[2], best[1], best[3], best[4]
    finally:
        wb.close()


def parse_checklist(rows, hrow, cols):
    out, seen = [], {}
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        item = str(g("item") or "").strip()
        if not item or item.startswith(("合计", "小计", "总计")):
            continue
        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        cat_raw = str(g("cat") or "").strip()
        cat = norm_cat(cat_raw)
        rec = {"row": i + 1, "item": item, "cat_raw": cat_raw, "cat": cat,
               "basis": str(g("basis") or "").strip(), "cycle": str(g("cycle") or "").strip()}
        if item in seen:
            rec["dup"] = seen[item]
        else:
            seen[item] = rec["row"]
        out.append(rec)
    return out


def parse_results(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        rec = {"row": i + 1, "bad": []}
        raw_date = g("date")
        rec["date"] = parse_date(raw_date)
        rec["date_raw"] = raw_date
        rec["inspector"] = str(g("inspector") or "").strip()
        rec["area"] = str(g("area") or "").strip()
        rec["item"] = str(g("item") or "").strip()
        rec["result_raw"] = str(g("result") or "").strip()
        rec["result"] = norm_result(g("result"))
        rec["desc"] = str(g("desc") or "").strip()
        rec["photo"] = str(g("photo") or "").strip()
        rec["dept"] = str(g("dept") or "").strip()
        rec["level_raw"] = str(g("level") or "").strip()
        rec["days_raw"] = to_int(g("days"))
        if not rec["item"] and not rec["date"]:
            continue
        out.append(rec)
    return out


# ---------- 分级和整改 ----------

def level_of(cat, desc, given=""):
    """重大/较大/一般：类别权重 + 问题描述里的高风险词（2 分/个，最多 4）+ 中风险词（1 分/个，最多 2）。
    ≥6 重大，4–5 较大，其余一般。表里写了「隐患等级」的按表里算。"""
    g = str(given or "").strip()
    if g in LEVELS:
        return g, f"表里指定 {g}"
    c = cat or CAT_OTHER
    w = CAT_WEIGHT.get(c, 1)
    high = [k for k in HIGH_WORDS if k in desc]
    mid = [k for k in MID_WORDS if k in desc]
    score = w + min(4, 2 * len(high)) + min(2, len(mid))
    lv = "重大" if score >= 6 else ("较大" if score >= 4 else "一般")
    detail = f"{c} {w} 分 + 高风险词 {len(high)} 个 + 中风险词 {len(mid)} 个 = {score} 分"
    return lv, detail


def build_hazards(recs, checklist, today, days_map, gap, soon):
    by_item = {c["item"]: c for c in checklist}
    out, seen, skipped = [], set(), []
    for r in recs:
        if r["result"] != "不合格":
            continue
        if not r["date"]:
            skipped.append((r, "检查日期认不出，算不出整改期限"))
            continue
        key = (r["date"], r["item"])
        if key in seen:
            skipped.append((r, "同一项同一天重复检查，只保留第一条"))
            continue
        seen.add(key)
        chk = by_item.get(r["item"])
        cat = (chk or {}).get("cat") or ""
        lv, why = level_of(cat, r["desc"], r["level_raw"])
        days = r["days_raw"] if r["days_raw"] is not None else days_map[lv]
        due = r["date"] + timedelta(days=days)
        recheck = due + timedelta(days=gap)
        if today > due:
            status, late = "逾期未整改", (today - due).days
        elif 0 <= (recheck - today).days <= soon:
            status, late = "即将到期复查", 0
        else:
            status, late = "整改中", 0
        out.append({
            "row": r["row"], "date": r["date"], "inspector": r["inspector"], "area": r["area"],
            "cat": cat, "item": r["item"], "desc": r["desc"], "photo": r["photo"],
            "dept": r["dept"] or r["area"] or "未指定", "dept_src": "表里填的" if r["dept"] else "按区域",
            "level": lv, "level_why": why, "days": days, "due": due, "recheck": recheck,
            "status": status, "late": late,
            "basis": (chk or {}).get("basis", ""), "cycle": (chk or {}).get("cycle", ""),
        })
    out.sort(key=lambda h: (h["date"], h["row"]))
    counter = {}
    for h in out:
        y = h["date"].year
        counter[y] = counter.get(y, 0) + 1
        h["no"] = f"YH{y}-{counter[y]:03d}"
    return out, skipped


def problem_list(checklist, recs, cols_i, cols_r, today):
    """check 用：✘ 必须改、⚠ 留意、· 提醒"""
    prob = []

    def add(lv, who, row, what, fix):
        prob.append((lv, who, row, what, fix))

    items = {c["item"]: c for c in checklist}
    if not checklist:
        add("✘", "检查项目表", 0, "一项也没读到",
            "检查项目表要有「检查项」「类别」两列，表头放在前几行，别合并单元格")

    for c in checklist:
        if not c["cat"]:
            add("✘", c["item"], c["row"], f"类别写的是「{c['cat_raw'] or '空'}」，认不出",
                "类别写：消防、用电、机械、危化、作业行为；确实不属于这几类的写「其他」，"
                "检查表里会归到「其他」一组")
        if c.get("dup"):
            add("⚠", c["item"], c["row"], f"检查项和第 {c['dup']} 行重复",
                "同一个检查项只留一行；周期不同的拆成两条并写清周期")

    seen = {}
    for r in recs:
        who = r["item"] or "（没写检查项）"
        if not r["date"]:
            add("✘", who, r["row"],
                f"检查日期认不出：{r['date_raw'] if r['date_raw'] is not None else '空着'}",
                "改成 2026-12-03 这样（或 Excel 日期格式、2026年12月3日、20261203）；日期是算整改期限和复查日的依据")
        if not r["result"]:
            add("✘", who, r["row"], f"结果写的是「{r['result_raw'] or '空'}」，认不出",
                "结果只能写：合格、不合格、不适用（也认 符合/不符合、√/×、N/A）")
        if not r["item"]:
            add("✘", "（空）", r["row"], "没写检查项", "每一行都要写检查项，和检查项目表里的名称对齐")
        elif r["item"] not in items:
            add("⚠", who, r["row"], "检查项目表里没有这一项",
                "在检查项目表里补上（写清类别、依据条款、周期），或者把这一行的名称改成和表里一致")
        if r["result"] == "不合格" and not r["desc"]:
            add("⚠", who, r["row"], "结果是不合格，但问题描述空着",
                "写清在哪、什么状态、有什么后果：整改通知和隐患台账都要用")
        if r["result"] == "不合格" and not r["photo"]:
            add("·", who, r["row"], "不合格但没有照片文件名",
                "有照片就写上文件名（不用写路径），整改通知里会带出来作为证据")
        if not r["inspector"]:
            add("⚠", who, r["row"], "检查人空着", "补上检查人：整改通知和检查表签字栏要用")
        if not r["area"]:
            add("⚠", who, r["row"], "区域空着", "补上区域；没填责任部门时，责任部门按区域算")
        if r["result"] == "不合格" and r["date"]:
            k = (r["date"], r["item"])
            seen.setdefault(k, []).append(r)
        if r["level_raw"] and r["level_raw"] not in LEVELS:
            add("⚠", who, r["row"], f"隐患等级写的是「{r['level_raw']}」，认不出",
                "要么留空按规则分级，要么只写：重大、较大、一般")
        if r["days_raw"] is not None and r["days_raw"] < 0:
            add("✘", who, r["row"], f"整改期限 {r['days_raw']} 天是负数", "填正整数天数，或留空按等级默认")

    for (d, item), rs in seen.items():
        if len(rs) > 1:
            rows = "、".join(str(x["row"]) for x in rs)
            add("✘", item, rs[0]["row"], f"同一项同一天重复检查（第 {rows} 行，{fmt_d(d)}）",
                "同一天同一项只留一条：删掉重复行，或者把其中一条改到实际的检查日期")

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
        print("  ".join(pad(v, widths[i], right=(i > 0 and re.fullmatch(r"-?[\d,]+(?:\.\d+)?", str(v))))
                       for i, v in enumerate(r)))


# ---------- Excel ----------

def ledger_xlsx(out, hazards, today, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    wb = Workbook()

    n_lv = {lv: sum(1 for h in hazards if h["level"] == lv) for lv in LEVELS}
    n_st = {s: sum(1 for h in hazards if h["status"] == s) for s in ("逾期未整改", "即将到期复查", "整改中")}
    depts = sorted({h["dept"] for h in hazards})

    ws = wb.active
    ws.title = "隐患台账"
    ws["A1"] = f"隐患台账（基准日 {today.isoformat()}）"
    ws["A1"].font = Font(bold=True, size=13)
    lines = [
        f"共 {len(hazards)} 条隐患：重大 {n_lv['重大']}、较大 {n_lv['较大']}、一般 {n_lv['一般']}；"
        f"部门 {len(depts)} 个",
        f"整改状态：逾期未整改 {n_st['逾期未整改']}、即将到期复查 {n_st['即将到期复查']}、"
        f"整改中 {n_st['整改中']}",
        "等级按类别权重 + 问题描述关键词打分；整改期限按等级给默认天数（重大 3、较大 7、一般 15），"
        "结果表里写了「整改期限」的按表里算；复查日 = 整改期限日。",
    ]
    lines += list(meta)
    for i, t in enumerate(lines, 2):
        ws.cell(i, 1, t)
    hrow = 2 + len(lines) + 1
    head = ["序号", "隐患编号", "检查日期", "检查人", "区域", "类别", "检查项", "问题描述",
            "隐患等级", "分级依据", "责任部门", "整改期限", "复查日期", "状态", "逾期天数",
            "依据条款", "照片"]
    for j, h in enumerate(head, 1):
        c = ws.cell(hrow, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.freeze_panes = ws.cell(hrow + 1, 4)
    widths = [5, 12, 11, 8, 12, 9, 30, 40, 7, 26, 10, 11, 11, 12, 7, 30, 20]
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    for r, h in enumerate(hazards, hrow + 1):
        vals = [r - hrow, h["no"], h["date"], h["inspector"], h["area"], h["cat"] or CAT_OTHER,
                h["item"], h["desc"], h["level"], h["level_why"], h["dept"], h["due"],
                h["recheck"], h["status"], h["late"] or "", h["basis"], h["photo"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            if j in (3, 12, 13):
                c.number_format = "yyyy-mm-dd"
            if j == 15:
                c.number_format = "0"
            if j in (7, 10):
                c.alignment = Alignment(wrap_text=True, vertical="top")
        if h["level"] == "重大":
            ws.cell(r, 9).fill = red
        elif h["level"] == "较大":
            ws.cell(r, 9).fill = yellow
        if h["status"] == "逾期未整改":
            for j in (12, 13, 14, 15):
                ws.cell(r, j).fill = red
        elif h["status"] == "即将到期复查":
            for j in (12, 13, 14):
                ws.cell(r, j).fill = yellow

    # 二、按部门
    ws2 = wb.create_sheet("按部门")
    head = ["责任部门", "隐患数", "重大", "较大", "一般", "逾期未整改", "即将复查", "最近整改期限"]
    for j, h in enumerate(head, 1):
        c = ws2.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    ws2.freeze_panes = "B2"
    for j, w in enumerate([18, 8, 7, 7, 7, 11, 9, 13], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    for r, dept in enumerate(depts, 2):
        hs = [h for h in hazards if h["dept"] == dept]
        near = min((h["due"] for h in hs), default=None)
        vals = [dept, len(hs)] + [sum(1 for h in hs if h["level"] == lv) for lv in LEVELS] + [
            sum(1 for h in hs if h["status"] == "逾期未整改"),
            sum(1 for h in hs if h["status"] == "即将到期复查"), near]
        for j, v in enumerate(vals, 1):
            c = ws2.cell(r, j, v)
            if j == 8:
                c.number_format = "yyyy-mm-dd"
    tot = ["合计", len(hazards)] + [n_lv[lv] for lv in LEVELS] + [
        n_st["逾期未整改"], n_st["即将到期复查"], None]
    for j, v in enumerate(tot, 1):
        c = ws2.cell(len(depts) + 2, j, v)
        c.font = Font(bold=True)

    # 三、逾期清单
    ws3 = wb.create_sheet("逾期清单")
    head = ["隐患编号", "责任部门", "区域", "类别", "隐患等级", "检查日期", "整改期限",
            "逾期天数", "问题描述", "状态"]
    for j, h in enumerate(head, 1):
        c = ws3.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    ws3.freeze_panes = "B2"
    for j, w in enumerate([12, 12, 12, 9, 8, 11, 11, 8, 46, 12], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w
    late = sorted([h for h in hazards if h["status"] == "逾期未整改"], key=lambda x: -x["late"])
    for r, h in enumerate(late, 2):
        vals = [h["no"], h["dept"], h["area"], h["cat"] or CAT_OTHER, h["level"], h["date"],
                h["due"], h["late"], h["desc"], h["status"]]
        for j, v in enumerate(vals, 1):
            c = ws3.cell(r, j, v)
            if j in (6, 7):
                c.number_format = "yyyy-mm-dd"
            if j == 5:
                c.fill = red
    if not late:
        ws3.cell(2, 1, "没有逾期未整改的隐患。")

    # 四、复查清单
    ws4 = wb.create_sheet("复查清单")
    head = ["隐患编号", "责任部门", "区域", "类别", "隐患等级", "整改期限", "复查日期",
            "还有几天", "状态", "问题描述"]
    for j, h in enumerate(head, 1):
        c = ws4.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    ws4.freeze_panes = "B2"
    for j, w in enumerate([12, 12, 12, 9, 8, 11, 11, 8, 12, 46], 1):
        ws4.column_dimensions[get_column_letter(j)].width = w
    upcoming = sorted([h for h in hazards if h["status"] != "逾期未整改"], key=lambda x: x["recheck"])
    for r, h in enumerate(upcoming, 2):
        left = (h["recheck"] - today).days
        vals = [h["no"], h["dept"], h["area"], h["cat"] or CAT_OTHER, h["level"], h["due"],
                h["recheck"], left, h["status"], h["desc"]]
        for j, v in enumerate(vals, 1):
            c = ws4.cell(r, j, v)
            if j in (6, 7):
                c.number_format = "yyyy-mm-dd"
            if j == 9 and h["status"] == "即将到期复查":
                c.fill = yellow
    if not upcoming:
        ws4.cell(2, 1, "没有待复查的隐患。")

    wb.save(str(out))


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


def write_ics(out, events, today):
    stamp = datetime.now().strftime("%Y%m%dT%H%M%SZ")
    lines = ["BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//Hopkit//安全检查 隐患复查提醒//CN",
             "CALSCALE:GREGORIAN", "METHOD:PUBLISH", "X-WR-CALNAME:隐患复查提醒"]
    for ev in events:
        d = ev["date"]
        raw = f"{ev['no']}|{d.isoformat()}|{ev['title']}"
        uid = hashlib.md5(raw.encode("utf-8")).hexdigest()[:24] + "@hopkit"
        lines += [
            "BEGIN:VEVENT",
            f"UID:{uid}",
            f"DTSTAMP:{stamp}",
            f"DTSTART;VALUE=DATE:{d.strftime('%Y%m%d')}",
            f"DTEND;VALUE=DATE:{(d + timedelta(days=1)).strftime('%Y%m%d')}",
            f"SUMMARY:{ics_esc(ev['title'])}",
            f"DESCRIPTION:{ics_esc(ev['desc'])}",
            "CATEGORIES:隐患复查",
            "TRANSP:TRANSPARENT",
            "BEGIN:VALARM",
            "ACTION:DISPLAY",
            "TRIGGER:PT9H",
            f"DESCRIPTION:{ics_esc(ev['title'])}",
            "END:VALARM",
            "END:VEVENT",
        ]
    lines.append("END:VCALENDAR")
    out.write_bytes(("\r\n".join(ics_fold(x) for x in lines) + "\r\n").encode("utf-8"))


def build_events(hazards, today):
    """复查日一条；已经逾期的把提醒放到今天，别让最急的从日历里消失"""
    ev = []
    for h in hazards:
        d = h["recheck"]
        where = h["area"] or h["dept"]
        brief = (h["desc"] or h["item"])[:24]
        if d < today:
            d = today
            head = f"隐患复查（已逾期 {h['late']} 天）：{h['no']} {where} {brief}"
        elif h["status"] == "即将到期复查":
            head = f"隐患复查（还有 {(h['recheck'] - today).days} 天）：{h['no']} {where} {brief}"
        else:
            head = f"隐患复查：{h['no']} {where} {brief}"
        ev.append({
            "no": h["no"], "date": d, "title": head[:80],
            "desc": (f"{h['level']}隐患｜{h['cat'] or CAT_OTHER}｜责任部门 {h['dept']}｜区域 {h['area'] or '—'}\n"
                     f"整改期限 {fmt_d(h['due'])}，复查 {fmt_d(h['recheck'])}\n问题：{h['desc'] or '（没写）'}\n"
                     f"依据：{h['basis'] or '—'}"),
        })
    ev.sort(key=lambda x: (x["date"], x["no"]))
    return ev


# ---------- Word ----------

class Doc:
    def __init__(self, landscape=False):
        from docx import Document
        from docx.shared import Cm
        self.d = Document()
        sec = self.d.sections[0]
        if landscape:
            sec.page_width, sec.page_height = Cm(29.7), Cm(21)
        else:
            sec.page_width, sec.page_height = Cm(21), Cm(29.7)
        sec.top_margin = sec.bottom_margin = Cm(1.8)
        sec.left_margin = sec.right_margin = Cm(1.8)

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

    def h(self, text, size=12):
        q = self.p(text, size, "黑体", True, before=8, after=3)
        q.paragraph_format.keep_with_next = True
        return q

    def table(self, head, rows, widths, size=9, align=None):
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
                if align and j in align:
                    from docx.enum.text import WD_ALIGN_PARAGRAPH
                    c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        for j, w in enumerate(widths):
            t.columns[j].width = Cm(w)
        self.p(after=2)
        return t

    def save(self, out):
        self.d.save(str(out))


def check_sheet_docx(out, checklist, hazards, today, meta):
    d = Doc(landscape=False)
    d.p("分类安全检查表", 18, "黑体", True, center=True, after=2)
    d.p(f"基准日 {today.isoformat()}　｜　检查项目 {len(checklist)} 项，{len({c['cat'] or CAT_OTHER for c in checklist})} 类"
        f"　｜　{meta}", 9, color=(110, 110, 110), center=True, after=8)
    d.p("检查日期：______________　　检查人：______________　　检查区域：______________", 10.5, after=10)

    by_cat = {}
    for c in checklist:
        by_cat.setdefault(c["cat"] or CAT_OTHER, []).append(c)
    order = [c for c in CATS if c in by_cat] + ([CAT_OTHER] if CAT_OTHER in by_cat else [])
    head = ["序号", "检查项", "依据条款", "周期", "检查结果", "问题记录"]
    widths = [1.0, 5.0, 4.0, 1.7, 3.4, 2.3]
    idx = 0
    for ci, cat in enumerate(order, 1):
        d.h(f"{ci}、{CAT_TITLE.get(cat, cat)}（{len(by_cat[cat])} 项）")
        rows = []
        for c in by_cat[cat]:
            idx += 1
            rows.append([idx, c["item"], c["basis"] or "—", c["cycle"] or "—",
                         "□合格　□不合格\n□不适用", ""])
        d.table(head, rows, widths, 9, align=(0, 3, 4))

    d.p(after=6)
    d.p("检查结论：□ 未发现隐患　□ 发现隐患 ______ 项（已转入隐患台账，编号：______________）", 10.5, after=10)
    d.table(None, [["检查人签字：", "被检查区域负责人签字：", "日期："]], [6.0, 6.0, 5.4], 10)
    d.hint("用法：打印后逐项在「检查结果」里打勾；不合格的在「问题记录」里写清位置和现象，"
           "拍照片并把文件名记在背面或台账里。回到电脑上把结果录成检查结果表，再跑一遍就能出隐患台账和整改通知。")
    n_bad = len(hazards)
    if n_bad:
        d.hint(f"本基准日已录入的不合格 {n_bad} 条，明细见隐患台账.xlsx 和整改通知.docx。")
    d.save(out)


def notice_docx(out, hazards, today, src):
    d = Doc(landscape=False)
    if not hazards:
        d.p("隐患整改通知", 18, "黑体", True, center=True, after=10)
        d.p("这份数据里没有不合格项，不需要发整改通知。", 11)
        d.save(out)
        return
    for i, h in enumerate(hazards):
        if i:
            d.d.add_page_break()
        d.p("隐患整改通知单", 17, "黑体", True, center=True, after=2)
        d.p(f"编号：{h['no']}　　签发日期：{today.isoformat()}", 9.5, center=True,
            color=(110, 110, 110), after=6)
        d.table(None, [
            ["隐患编号", h["no"], "隐患等级", h["level"]],
            ["检查日期", fmt_d(h["date"]), "检查人", h["inspector"] or "—"],
            ["检查区域", h["area"] or "—", "责任部门", h["dept"]],
            ["检查项", h["item"], "类别", CAT_TITLE.get(h["cat"] or CAT_OTHER, CAT_OTHER)],
            ["整改期限", fmt_d(h["due"]), "复查日期", fmt_d(h["recheck"])],
        ], [3.2, 5.5, 3.2, 5.5], 9.5)

        d.h("一、问题描述")
        d.p(h["desc"] or "（结果表里没写问题描述，检查人补充）", 11)
        if h["photo"]:
            d.p(f"现场照片：{h['photo']}（照片另附）", 9.5, color=(90, 90, 90))

        d.h("二、依据")
        d.p(f"检查项：{h['item']}；依据：{h['basis'] or '见公司安全检查制度'}。", 10.5)
        d.p(f"分级说明：{h['level_why']}，定为{h['level']}隐患。", 9.5, color=(90, 90, 90))

        d.h("三、整改要求")
        d.p("1. " + LEVEL_ADVICE[h["level"]].format(days=h["days"]), 10.5, after=3)
        d.p("2. " + CAT_ADVICE.get(h["cat"] or CAT_OTHER, "按公司安全管理制度整改，整改过程留存记录和照片。"),
            10.5, after=3)
        d.p(f"3. 整改期限 {fmt_d(h['due'])}（{h['days']} 天）；{fmt_d(h['recheck'])} 复查，"
            f"复查不通过的重新下发整改通知并升级管理。", 10.5, after=3)
        d.p("4. 整改期间发生险情立即停工撤人，并报告安全管理部门。", 10.5, after=8)

        d.p("签发：____________________　　接收（责任部门）：____________________", 10.5, after=6)

        d.h("四、回执（整改完成后交回）")
        d.table(None, [
            ["整改情况", ""],
            ["整改完成日期", ""],
            ["整改责任人签字", ""],
            ["复查结论", "□ 通过　□ 不通过（原因：　　　　　　　　）"],
            ["复查人签字 / 日期", ""],
        ], [4.2, 13.2], 10)
        d.p("注：整改前后的对比照片、更换的备件单据、培训签到表随回执一并交回，作为闭环依据。",
            9, color=(110, 110, 110))
    d.save(out)


# ---------- 命令 ----------

def parse_days(s):
    parts = [p.strip() for p in str(s).split(",")]
    if len(parts) != 3:
        raise hk.UserError("--days 要写成三个数字：重大,较大,一般，例如 3,7,15")
    try:
        vals = [int(p) for p in parts]
    except ValueError:
        raise hk.UserError("--days 里只能写整数天数，例如 3,7,15") from None
    if any(v < 0 for v in vals):
        raise hk.UserError("--days 不能是负数")
    return dict(zip(LEVELS, vals))


def base_date(a):
    if getattr(a, "today", None):
        d = parse_date(a.today)
        if d is None:
            raise hk.UserError("--today 要写成 2026-06-30 这样")
        return d
    return date.today()


def load(a):
    f1 = hk.need_file(a.items, ".xlsx", ".xlsm", ".csv", ".xls")
    f2 = hk.need_file(a.results or a.items, ".xlsx", ".xlsm", ".csv", ".xls")
    rows_i, sheet_i, hrow_i, cols_i = load_table(
        f1, getattr(a, "sheet_items", None), ITEM_ALIASES, ITEM_ORDER, ("item", "cat"))
    if hrow_i is None or "item" not in cols_i:
        raise hk.UserError("检查项目表没认出「检查项」列：表头写上 检查项 / 检查项目，放在前几行")
    checklist = parse_checklist(rows_i, hrow_i, cols_i)
    if not checklist:
        raise hk.UserError("检查项目表里一项目也没读到：检查是不是从表头下面就开始空着")

    rows_r, sheet_r, hrow_r, cols_r = load_table(
        f2, getattr(a, "sheet_results", None), RES_ALIASES, RES_ORDER, ("date", "item", "result"))
    if hrow_r is None or "item" not in cols_r or "result" not in cols_r:
        raise hk.UserError("检查结果表没认出「检查项」「结果」两列：表头写上 检查项、检查结果")
    results = parse_results(rows_r, hrow_r, cols_r)
    if not results:
        raise hk.UserError("检查结果表里一条记录也没读到：检查是不是只有表头")

    today = base_date(a)
    days_map = parse_days(getattr(a, "days", "3,7,15"))
    gap = getattr(a, "recheck_gap", 0)
    soon = getattr(a, "soon", 3)
    if soon < 0 or gap < 0:
        raise hk.UserError("--soon 和 --recheck-gap 不能是负数")
    hazards, skipped = build_hazards(results, checklist, today, days_map, gap, soon)
    prob = problem_list(checklist, results, cols_i, cols_r, today)
    return {
        "f1": f1, "f2": f2, "sheet_i": sheet_i, "sheet_r": sheet_r,
        "cols_i": cols_i, "cols_r": cols_r, "checklist": checklist, "results": results,
        "hazards": hazards, "skipped": skipped, "prob": prob, "today": today,
        "days": days_map, "gap": gap, "soon": soon,
    }


def cmd_build(a):
    L = load(a)
    items, results, hazards, prob, today = L["checklist"], L["results"], L["hazards"], L["prob"], L["today"]
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(out_dir / "隐患台账.xlsx")
    sheet_doc = hk.new_path(out_dir / "分类检查表.docx")
    notice = hk.new_path(out_dir / "整改通知.docx")
    ics = hk.new_path(out_dir / "复查提醒.ics")

    meta = [f"数据来源：{L['f1'].name}（检查项目，工作表「{L['sheet_i']}」）、"
            f"{L['f2'].name}（检查结果，工作表「{L['sheet_r']}」）"]
    ledger_xlsx(xls, hazards, today, meta)
    check_sheet_docx(sheet_doc, items, hazards, today,
                     f"来源：{L['f1'].name}·{L['sheet_i']}")
    notice_docx(notice, hazards, today, f"{L['f2'].name}·{L['sheet_r']}")
    events = build_events(hazards, today)
    write_ics(ics, events, today)

    ok = [r for r in results if r["result"] == "合格"]
    na = [r for r in results if r["result"] == "不适用"]
    bad = [r for r in results if r["result"] == "不合格"]
    lv_n = {lv: sum(1 for h in hazards if h["level"] == lv) for lv in LEVELS}
    late = [h for h in hazards if h["status"] == "逾期未整改"]
    soon_h = [h for h in hazards if h["status"] == "即将到期复查"]

    print(f"读表：{L['f1'].name}（{len(items)} 项，{len({c['cat'] or CAT_OTHER for c in items})} 类）"
          f"　{L['f2'].name}（{len(results)} 条记录）")
    print(f"基准日 {today.isoformat()}　整改期限（重大/较大/一般）："
          f"{L['days']['重大']}/{L['days']['较大']}/{L['days']['一般']} 天　"
          f"复查提前提醒 {L['soon']} 天")
    print("认出检查项目列：" + "、".join(ITEM_NAME[r] for r in ITEM_ORDER if r in L["cols_i"]))
    print("认出检查结果列：" + "、".join(RES_NAME[r] for r in RES_ORDER if r in L["cols_r"]))
    print(f"\n一、检查结果：合格 {len(ok)}、不合格 {len(bad)}、不适用 {len(na)}")
    print(f"   不合格转隐患 {len(hazards)} 条：重大 {lv_n['重大']}、较大 {lv_n['较大']}、一般 {lv_n['一般']}")
    if L["skipped"]:
        print(f"   另有 {len(L['skipped'])} 条不合格没进台账：")
        for r, why in L["skipped"][:5]:
            print(f"     第 {r['row']} 行 {r['item']}：{why}")

    print(f"\n二、隐患台账（共 {len(hazards)} 条）")
    if hazards:
        print_table(["隐患编号", "检查日期", "等级", "责任部门", "类别", "整改期限", "复查日期", "状态"],
                    [[h["no"], fmt_d(h["date"]), h["level"], h["dept"], h["cat"] or CAT_OTHER,
                      fmt_d(h["due"]), fmt_d(h["recheck"]),
                      h["status"] + (f" {h['late']} 天" if h["late"] else "")] for h in hazards])
    else:
        print("  没有不合格项，台账是空的。")

    print(f"\n三、逾期未整改 {len(late)} 条、即将到期复查 {len(soon_h)} 条")
    for h in late:
        print(f"  ✘ {h['no']} 逾期 {h['late']} 天：{h['item']}（{h['dept']}）")
    for h in soon_h:
        print(f"  ⚠ {h['no']} 复查日 {fmt_d(h['recheck'])}：{h['item']}（{h['dept']}）")

    print(f"\n数据检查：✘ {sum(1 for p in prob if p[0] == '✘')} 条，"
          f"⚠ {sum(1 for p in prob if p[0] == '⚠')} 条"
          + ("（先跑 check 看怎么改）" if any(p[0] == "✘" for p in prob) else ""))

    print("\n已生成：")
    print(f"  {sheet_doc}")
    print(f"    分类检查表：{len(items)} 项按 {len({c['cat'] or CAT_OTHER for c in items})} 类分组，"
          "每项带依据条款、周期、合格/不合格/不适用打勾栏，末尾签字栏（A4 纵向）")
    print(f"  {xls}")
    print(f"    4 张表：隐患台账（{len(hazards)} 条）、按部门、逾期清单（{len(late)}）、复查清单")
    print(f"  {notice}")
    print(f"    整改通知：一隐患一页，{len(hazards)} 页，带整改要求、期限、复查日和回执")
    print(f"  {ics}")
    print(f"    {len(events)} 条日历：复查日一条，逾期的提醒落在今天")
    print("\n口径：等级按类别权重 + 问题关键词打分；整改期限按等级给默认天数，"
          "结果表有「整改期限」列按表里；复查日 = 整改期限日。隐患等级和期限是人定的，脚本只是给个起点。")
    return 0


def cmd_check(a):
    L = load(a)
    prob, items, results = L["prob"], L["checklist"], L["results"]
    bad = [p for p in prob if p[0] == "✘"]
    warn = [p for p in prob if p[0] == "⚠"]
    info = [p for p in prob if p[0] == "·"]

    print(f"安全检查数据检查：{L['f1'].name}（{len(items)} 项）　{L['f2'].name}"
          f"（{len(results)} 条记录）　基准日 {L['today'].isoformat()}")
    print("认出检查项目列：" + "、".join(ITEM_NAME[r] for r in ITEM_ORDER if r in L["cols_i"]))
    print("认出检查结果列：" + "、".join(RES_NAME[r] for r in RES_ORDER if r in L["cols_r"]))
    for role, label in (("cat", "类别"), ("basis", "依据条款"), ("cycle", "周期")):
        if role not in L["cols_i"]:
            print(f"  ⚠ 检查项目表没有「{label}」列：检查表里这一栏会空着")
    print()

    def dump(rows, tag, head):
        if not rows:
            print(f"{tag} {head}（0）")
            return
        print(f"{tag} {head}（{len(rows)}）")
        for i, (lv, nm, rn, what, fix) in enumerate(rows, 1):
            print(f"  {i}. {nm}（第 {rn} 行）　{what}")
            print(f"     怎么改：{fix}")

    dump(bad, "✘", "必须改：不改的话检查表、隐患台账和整改期限都会错")
    print()
    dump(warn, "⚠", "留意：数据缺口，不影响出表但要补")
    print()
    dump(info, "·", "看情况：提醒一下，不算错")

    print(f"\n合计：检查项 {len(items)}、记录 {len(results)}；✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
    if bad:
        print("先把 ✘ 改掉，再跑 build；不然隐患编号、整改期限和复查日都不可信。")
    else:
        print("✘ 没有；可以跑 build 出检查表、隐患台账、整改通知和复查提醒。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    today = base_date(a)
    out_dir = Path(a.out).expanduser() if a.out else Path.cwd()
    if out_dir.suffix.lower() == ".xlsx":
        out_dir = out_dir.parent

    items = [
        ["灭火器压力表在绿区，铅封完好，在有效期内", "消防", "《建筑灭火器配置验收及检查规范》GB 50444-2008 第 5.3 条", "每月"],
        ["安全出口、疏散通道畅通，无堆物、无锁闭", "消防", "《消防法》第十六条、第二十八条", "每周"],
        ["室内消火栓箱内水带、水枪齐全，阀门无渗漏", "消防", "《消防给水及消火栓系统技术规范》GB 50974-2014", "每月"],
        ["应急照明和疏散指示标志通电正常", "消防", "《建筑设计防火规范》GB 50016-2014 第 10.3 节", "每月"],
        ["配电箱箱门关闭上锁，箱内无杂物", "用电", "《用电安全导则》GB/T 13869-2017", "每周"],
        ["电缆、插座无破损裸露，无临时私拉乱接", "用电", "《用电安全导则》GB/T 13869-2017 第 6.2 条", "每周"],
        ["设备外壳可靠接地，漏电保护器动作正常", "用电", "《低压配电设计规范》GB 50054-2011", "每月"],
        ["设备防护罩、防护栏齐全，联锁有效", "机械", "《生产设备安全卫生设计总则》GB 5083-1999", "每周"],
        ["行车、叉车等特种设备在检验有效期内，持证操作", "机械", "《特种设备安全法》第四十条", "每月"],
        ["急停按钮、警示标识完好", "机械", "《机械安全 急停功能》GB/T 16754-2008", "每月"],
        ["危化品分区分类存放，标识和安全技术说明书齐全", "危化", "《危险化学品安全管理条例》第二十四条", "每周"],
        ["危化品库房通风良好，无泄漏，配备吸附材料", "危化", "《常用化学危险品贮存通则》GB 15603-1995", "每月"],
        ["作业人员按规定佩戴劳动防护用品", "作业行为", "《安全生产法》第五十四条", "每日"],
        ["动火、高处、受限空间作业办票、监护到位", "作业行为", "《安全生产法》第四十三条", "每班"],
        ["交接班记录、巡检记录完整", "作业行为", "公司《安全记录管理制度》", "每日"],
    ]

    def d(off):
        return today - timedelta(days=off)

    results = [
        [d(20), "李强", "成品仓库", items[1][0], "不合格",
         "东侧安全出口前堆放成品托盘，安全出口被货物堵塞并锁闭", "20261115_仓库东门.jpg", "仓储部", "", ""],
        [d(30), "陈静", "危化品库", items[11][0], "不合格",
         "库房排风扇停用，地面有溶剂泄漏痕迹，吸附材料缺失", "20261105_危化品库.jpg", "仓储部", "", ""],
        [d(4), "王敏", "机加工车间", items[7][0], "不合格",
         "3 号车床主轴防护罩缺失，联锁开关被短接", "20261201_车床.jpg", "生产部", "", ""],
        [d(2), "赵磊", "装配车间", items[12][0], "不合格",
         "2 名员工未戴安全帽进入装配区", "20261203_装配区.jpg", "生产部", "", ""],
        [d(10), "李强", "配电房", items[4][0], "不合格",
         "2 号配电箱箱门未锁，箱内堆放手套和包装带", "20261125_配电房.jpg", "设备部", "", ""],
        [d(1), "王敏", "机加工车间", items[0][0], "合格", "", "", "生产部", "", ""],
        [d(1), "王敏", "机加工车间", items[9][0], "合格", "", "", "生产部", "", ""],
        [d(1), "王敏", "机加工车间", items[6][0], "合格", "", "", "生产部", "", ""],
        [d(7), "赵磊", "成品仓库", items[10][0], "合格", "", "", "仓储部", "", ""],
        [d(7), "赵磊", "成品仓库", items[5][0], "合格", "", "", "仓储部", "", ""],
        [d(3), "陈静", "装配车间", items[13][0], "不适用", "本期没有动火、高处和受限空间作业", "", "生产部", "", ""],
        [d(3), "陈静", "装配车间", items[14][0], "合格", "", "", "生产部", "", ""],
        [d(5), "李强", "锅炉房", items[6][0], "不适用", "锅炉房已停用", "", "设备部", "", ""],
    ]

    def sheet(path, title, head, rows, widths, fmts):
        wb = Workbook()
        ws = wb.active
        ws.title = title
        ws["A1"] = f"示例{title}（检查项、日期、人名都是编的，只用来试 check / build）"
        ws["A1"].font = Font(bold=True, size=12)
        for j, h in enumerate(head, 1):
            c = ws.cell(2, j, h)
            c.font = Font(bold=True)
            c.fill = PatternFill("solid", fgColor="DCE6F1")
            c.alignment = Alignment(horizontal="center")
        for i, row in enumerate(rows, 3):
            for j, v in enumerate(row, 1):
                c = ws.cell(i, j, v)
                if j in fmts:
                    c.number_format = fmts[j]
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w
        ws.freeze_panes = "A3"
        wb.save(str(path))

    p1 = hk.new_path(out_dir / "检查项目.xlsx")
    sheet(p1, "检查项目", ["检查项", "类别", "依据条款", "周期"], items,
          [46, 10, 46, 8], {})
    p2 = hk.new_path(out_dir / "检查结果.xlsx")
    sheet(p2, "检查结果",
          ["检查日期", "检查人", "区域", "检查项", "结果", "问题描述", "照片文件名", "责任部门",
           "隐患等级", "整改期限"],
          results, [12, 8, 12, 46, 8, 40, 24, 10, 9, 9], {1: "yyyy-mm-dd"})

    print(f"已存：{p1}")
    print(f"已存：{p2}")
    print(f"\n检查项目 {len(items)} 项，5 类（消防 4、用电 3、机械 3、危化 2、作业行为 3），带依据条款和周期。")
    print(f"检查结果 {len(results)} 条：合格 {sum(1 for r in results if r[4] == '合格')}、"
          f"不合格 {sum(1 for r in results if r[4] == '不合格')}、"
          f"不适用 {sum(1 for r in results if r[4] == '不适用')}。")
    print("故意埋了三类问题，用来验收台账状态和日历：")
    print("  1. 逾期未整改：危化品库溶剂泄漏（30 天前检查，危化 4 分 + 泄漏/停用/缺失 4 分 = 8 分 → 重大，"
          "期限 3 天，已逾期 27 天）；成品仓库安全出口被货物堵塞并锁闭（20 天前检查 → 重大，已逾期 17 天）")
    print("  2. 即将到期复查：车床防护罩缺失，4 天前检查 → 较大，期限 7 天，复查日还有 3 天")
    print("  3. 一般隐患：2 名员工未戴安全帽，2 天前检查 → 一般，期限 15 天")
    print("  另外还有配电箱箱门未锁（较大，已逾期 3 天）、合格 6 条、不适用 2 条。")
    print(f"\n数据本身是干净的（结果、类别、日期都对得上），以 {today.isoformat()} 为基准日。")
    print("接着跑：check 检查项目.xlsx 检查结果.xlsx　和　build 检查项目.xlsx 检查结果.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读检查项目表和结果表、能写隐患台账 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '?')}：能写分类检查表和整改通知 Word")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    print("日历 .ics 是手写的，只用标准库，不需要额外装包。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="sfy.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    def common(c, both=True):
        c.add_argument("items", help="检查项目表（检查项、类别、依据条款、周期）")
        if both:
            c.add_argument("results", nargs="?",
                           help="检查结果表；和检查项目表在同一个 Excel 里时可以省略")
            c.add_argument("--sheet-items", help="检查项目表在第几张表")
            c.add_argument("--sheet-results", help="检查结果表在第几张表")
        c.add_argument("--today", help="按哪天算（默认今天），试数据时用")

    c = s.add_parser("build", help="出分类检查表、隐患台账、整改通知和复查提醒")
    common(c)
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c.add_argument("--days", default="3,7,15", help="整改期限默认天数：重大,较大,一般（默认 3,7,15）")
    c.add_argument("--recheck-gap", type=int, default=0, help="复查日 = 整改期限 + 几天（默认 0）")
    c.add_argument("--soon", type=int, default=3, help="复查日在几天内算「即将到期」（默认 3）")

    c = s.add_parser("check", help="查数据：结果取值、类别、日期、重复检查、缺项")
    common(c)

    c = s.add_parser("sample", help="造两份示例表，里面埋了逾期、到期复查、一般隐患")
    c.add_argument("--out", help="存到哪个目录")
    c.add_argument("--today", help="按哪天算（默认今天）")

    return hk.run(p, {"build": cmd_build, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
