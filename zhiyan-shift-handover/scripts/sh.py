"""交接班记录助手：读班次记录表（日期、班次、交班人、接班人、交接事项、类别、状态、跟进人、备注），
也认一份交接记录 txt/md（按行拆），把上一班没结的事项自动承接到下一班，查漏填、时间断档、重复登记、
异常没有跟进人、状态和备注矛盾，出《交接班记录.docx》（按班次一页）、《待跟进清单.xlsx》和《班组汇总.xlsx》。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
import unicodedata
from difflib import SequenceMatcher
from datetime import date, datetime, timedelta
from pathlib import Path

import hk_route as hk

DISCLAIM = ("交接班记录只按表里登记的内容整理：没登记的事项不会自己出现，自动承接的事项标着「承接自」，"
            "要当班确认后再签字。状态和备注对不上的，check 会列出来，改完再出记录。")

HEAD_FILL = "DCE6F1"
WARN_FILL = "FFF2CC"
BAD_FILL = "F8CBAD"
CALM_FILL = "E2EFDA"

WEEK = ("周一", "周二", "周三", "周四", "周五", "周六", "周日")

# 班次排序：同一天里按这个顺序排，认不出的一律排在后面
SHIFT_SEQ = ("常白班", "早班", "白班", "日班", "上午班", "中班", "下午班", "小班",
             "晚班", "夜班", "大夜班", "小夜班", "甲班", "乙班", "丙班", "丁班")

CATS = ("生产", "设备", "安全", "物料", "其他")
CAT_ALIAS = [
    ("生产", ("生产", "产量", "工艺", "质量", "品质", "运行", "订单", "计划")),
    ("设备", ("设备", "机器", "机台", "设施", "仪表", "电气", "机械", "空调", "锅炉")),
    ("安全", ("安全", "消防", "环保", "职业健康", "隐患", "巡检")),
    ("物料", ("物料", "原料", "材料", "包材", "备件", "工具", "辅料", "库存", "库房")),
    ("其他", ("其他", "其它", "综合", "行政", "人员", "培训", "交接")),
]

DONE_WORDS = ("已完成", "完成", "已处理", "已解决", "已闭环", "已关闭", "已修复", "已恢复",
              "正常", "已交接", "ok", "是", "已做好", "已更换")
OPEN_WORDS = ("未完成", "待跟进", "跟进中", "处理中", "进行中", "待处理", "待办", "未处理",
              "待确认", "未解决", "待修", "待料", "未修复", "未交接", "待复检", "待复查")

EXC_WORDS = ("异常", "故障", "停机", "报警", "泄漏", "渗漏", "事故", "不良", "返工", "报修",
             "维修", "损坏", "断裂", "超温", "偏高", "偏高", "超压", "跳闸", "停线", "客诉",
             "退货", "隐患", "冒烟", "异响", "抖动", "缺料", "短路")

PENDING_HINTS = ("等配件", "等料", "等厂家", "等通知", "等确认", "等审批", "等回复", "等质检",
                 "等检验", "等发货", "等排产", "待修", "待检", "待确认", "待料", "待发货",
                 "未到货", "未到", "没到", "未修复", "未处理", "未解决", "还没", "尚未",
                 "缺件", "待定", "看情况")
DONE_HINTS = ("已完成", "已处理", "已修复", "已恢复", "已换好", "已更换", "已解决", "已闭环",
              "恢复正常", "运行正常", "已清理", "已入库")

FIELD_CN = {"date": "日期", "shift": "班次", "hand": "交班人", "take": "接班人", "cat": "类别",
            "item": "交接事项", "status": "状态", "owner": "跟进人", "due": "截止日",
            "remark": "备注", "no": "事项编号"}
FIELD_ORDER = ["date", "shift", "hand", "take", "item", "cat", "status", "owner", "due",
               "remark", "no"]

ALIASES = {
    "date": ("日期", "班次日期", "交接日期", "值班日期", "记录日期", "工作日期", "日"),
    "shift": ("班次", "班别", "班次名称", "值班班次", "班组班次", "班"),
    "hand": ("交班人", "交班", "交班人员", "交班者", "上一班", "移交人"),
    "take": ("接班人", "接班", "接班人员", "接班者", "下一班", "接收人"),
    "item": ("交接事项", "事项", "交接内容", "内容", "事项内容", "工作事项", "交接项目"),
    "cat": ("类别", "事项类别", "分类", "类型", "事项分类"),
    "status": ("状态", "处理状态", "事项状态", "完成情况", "是否完成", "进度"),
    "owner": ("跟进人", "责任人", "负责人", "跟进", "处理人", "承办人"),
    "due": ("截止日", "截止日期", "计划完成日", "跟进截止日", "到期日", "期限", "要求完成日"),
    "remark": ("备注", "说明", "情况说明", "补充说明", "处理情况", "处置"),
    "no": ("事项编号", "编号", "交接编号", "事项号", "序号"),
}

REQUIRED = ("date", "item", "status")
RECOMMEND = ("shift", "hand", "take")

NEED = {
    "date": "「日期」列（表头写 日期 / 班次日期 / 交接日期）",
    "item": "「交接事项」列（表头写 交接事项 / 事项 / 交接内容）",
    "status": "「状态」列（表头写 状态 / 处理状态 / 完成情况）",
}

KINDS = [
    ("date", "✘", "日期认不出"),
    ("blank", "✘", "漏填（交班人、接班人、状态）"),
    ("empty_item", "✘", "事项内容空着"),
    ("status_word", "✘", "状态写法认不出"),
    ("gap", "✘", "时间断档"),
    ("missing_shift", "✘", "缺班"),
    ("dup", "⚠", "同一事项重复登记"),
    ("no_owner", "✘", "异常没有跟进人"),
    ("contradict", "⚠", "状态和备注矛盾"),
    ("due", "⚠", "截止日认不出或已过期"),
    ("cat", "⚠", "类别认不出"),
    ("hand_mix", "⚠", "同一班次交班人/接班人不一致"),
    ("name", "⚠", "同一个人写法不一致"),
]

EXCLUDE = ("合计", "小计", "总计", "汇总")
FW = str.maketrans("０１２３４５６７８９．／－：　", "0123456789./-: ")


# ---------- 通用小工具 ----------

def sval(v):
    if v is None:
        return ""
    if isinstance(v, datetime):
        return f"{v:%Y-%m-%d}"
    if isinstance(v, date):
        return f"{v:%Y-%m-%d}"
    if isinstance(v, float) and v == int(v):
        return str(int(v))
    return str(v).strip()


def norm(s):
    t = str(s or "").replace("\n", "").replace("\r", "")
    t = re.sub(r"[（(][^）)]*[）)]", "", t)
    return re.sub(r"[\s　,，。、;；:：!！?？\"'“”‘’]", "", t).lower()


def dw(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n, right=False):
    s = str(s)
    k = max(0, n - dw(s))
    return (" " * k + s) if right else (s + " " * k)


def print_table(head, rows):
    if not rows:
        return
    widths = [max(dw(h), *(dw(r[i]) if i < len(r) else 0 for r in rows))
              for i, h in enumerate(head)]
    print("  ".join(pad(h, w) for h, w in zip(head, widths)))
    print("  ".join("-" * w for w in widths))
    for r in rows:
        print("  ".join(pad(r[i] if i < len(r) else "", w) for i, w in enumerate(widths)))


def num(x, nd=2):
    if x is None:
        return ""
    v = round(float(x), nd)
    if v == int(v):
        return str(int(v))
    return f"{v:.{nd}f}".rstrip("0").rstrip(".")


def fmt_pct(x, nd=1):
    return "—" if x is None else f"{x * 100:.{nd}f}%"


def clip(s, n):
    s = str(s or "")
    return s if dw(s) <= n else s[:max(1, n - 1)] + "…"


def wd_cn(d):
    return WEEK[d.weekday()]


def similar(a, b):
    """两条事项文字有多像：0–1。"""
    if not a or not b:
        return 0.0
    if a == b:
        return 1.0
    return SequenceMatcher(None, a, b).ratio()


def prefix_len(a, b):
    n = 0
    for x, y in zip(a, b):
        if x != y:
            break
        n += 1
    return n


# ---------- 日期 ----------

EXCEL_EPOCH = datetime(1899, 12, 30)
SERIAL_MIN, SERIAL_MAX = 20000, 80000


def parse_date(v, default_year=None):
    if v is None:
        return None
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        f = float(v)
        if SERIAL_MIN <= f <= SERIAL_MAX:
            try:
                return (EXCEL_EPOCH + timedelta(days=f)).date()
            except (OverflowError, ValueError):
                return None
        if 19000101 <= int(f) <= 20991231:
            s = str(int(f))
            try:
                return date(int(s[:4]), int(s[4:6]), int(s[6:]))
            except ValueError:
                return None
        return None
    s = str(v).strip().translate(FW).strip()
    if not s:
        return None
    s = s.split("T")[0].split(" ")[0]
    m = re.fullmatch(r"(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})日?", s)
    if m:
        try:
            return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            return None
    m = re.fullmatch(r"(\d{4})(\d{2})(\d{2})", s)
    if m:
        try:
            return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            return None
    if default_year:
        m = re.fullmatch(r"(\d{1,2})[-/.月](\d{1,2})日?", s)
        if m:
            try:
                return date(default_year, int(m.group(1)), int(m.group(2)))
            except ValueError:
                return None
    return None


# ---------- 状态、类别 ----------

def status_kind(raw):
    """返回 (done / open / ?, 说明)。"""
    n = norm(raw)
    if not n:
        return "?", "空着"
    for w in OPEN_WORDS:
        if norm(w) in n:
            return "open", "未完成"
    for w in DONE_WORDS:
        if norm(w) in n:
            return "done", "已完成"
    return "?", "认不出"


def cat_kind(raw):
    n = norm(raw)
    if not n:
        return "", False
    for cat, words in CAT_ALIAS:
        for w in words:
            if norm(w) in n:
                return cat, True
    return "其他", False


NEG_WORDS = ("无异常", "没有异常", "未见异常", "未发现异常", "无故障", "无报警", "无隐患")


def is_exception(rec):
    """异常：文字里有异常词，或者设备/安全的未结事项。「无异常」这类否定说法先去掉。"""
    text = norm(rec["item"]) + norm(rec["remark"])
    for w in NEG_WORDS:
        text = text.replace(norm(w), "")
    if any(norm(w) in text for w in EXC_WORDS):
        return True
    return rec["cat"] in ("设备", "安全") and rec["status"] != "done"


def shift_rank(name):
    n = norm(name)
    for i, k in enumerate(SHIFT_SEQ):
        if norm(k) in n:
            return i
    return 50


# ---------- 读表 ----------

def read_book(f, sheet=None):
    if f.suffix.lower() in (".csv", ".txt"):
        return read_csv(f), f.stem
    from openpyxl import load_workbook
    try:
        wb = load_workbook(str(f), read_only=True, data_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"读不了 {f.name}：{e}。只支持 .xlsx、.xlsm、.csv")
    names = wb.sheetnames
    if sheet:
        if sheet not in names:
            raise hk.UserError(f"{f.name} 里没有「{sheet}」这个工作表；现有：" + "、".join(names))
        names = [sheet]
    best = None
    for nm in names:
        rows = [list(r) for r in wb[nm].iter_rows(values_only=True)]
        hit = detect_header(rows)
        if hit and (best is None or len(hit[1]) > len(best[2])):
            best = (nm, rows, hit[1], hit[0])
    wb.close()
    if best is None:
        raise hk.UserError(no_header_msg(f.name))
    return best[1], best[0]


def read_csv(f):
    raw = f.read_bytes()
    text = None
    for enc in ("utf-8-sig", "gb18030", "utf-8"):
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            pass
    if text is None:
        text = raw.decode("utf-8", "replace")
    return [list(r) for r in csv.reader(io.StringIO(text))]


def match_headers(cells):
    found, used = {}, set()
    for j, raw in enumerate(cells):
        h = norm(raw)
        if not h:
            continue
        best, best_score = None, 0
        for field in FIELD_ORDER:
            for a in ALIASES[field]:
                a = norm(a)
                if not a:
                    continue
                if h == a:
                    score = 1000 + len(a)
                elif h.endswith(a):
                    score = 600 + len(a)
                elif h.startswith(a):
                    score = 400 + len(a)
                elif len(a) >= 2 and a in h:
                    score = 200 + len(a)
                else:
                    continue
                if score > best_score and field not in found:
                    best, best_score = field, score
        if best and best not in found and j not in used:
            found[best] = j
            used.add(j)
    return found


def detect_header(rows):
    best = None
    for i, r in enumerate(rows[:15]):
        cols = match_headers(r)
        if len(cols) < 3 or "item" not in cols:
            continue
        score = len(cols) * 10 + (20 if "date" in cols else 0) + (15 if "status" in cols else 0)
        if best is None or score > best[0]:
            best = (score, cols, i)
    return (best[2], best[1]) if best else None


def no_header_msg(name):
    return (f"{name} 里没认出表头。第一行至少要写「日期」「交接事项」「状态」三列，"
            f"再带上「班次」「交班人」「接班人」「类别」「跟进人」「备注」；"
            f"没有示例表可以先跑 sample 造一份。")


def cell(r, j):
    return r[j] if j is not None and j < len(r) else None


# ---------- 记录 ----------

def name_key(s):
    return re.sub(r"\s+", "", str(s or "").replace("　", "").lower())


def parse_records(rows, hrow, cols):
    recs = []
    for i in range(hrow + 1, len(rows)):
        r = rows[i]
        if not any(sval(c) for c in r):
            continue
        if any(t in sval(cell(r, cols[k])) for t in EXCLUDE
               for k in ("date", "item", "hand") if k in cols):
            continue
        d = parse_date(cell(r, cols.get("date")))
        cat, cat_ok = cat_kind(cell(r, cols.get("cat")))
        st, _ = status_kind(cell(r, cols.get("status")))
        rec = {
            "row": i + 1,
            "date": d,
            "raw_date": cell(r, cols.get("date")),
            "shift": sval(cell(r, cols.get("shift"))) or "未写班次",
            "raw_shift": cell(r, cols.get("shift")),
            "hand_raw": "" if cell(r, cols.get("hand")) is None else str(cell(r, cols.get("hand"))),
            "take_raw": "" if cell(r, cols.get("take")) is None else str(cell(r, cols.get("take"))),
            "item": sval(cell(r, cols.get("item"))),
            "cat": cat,
            "cat_ok": cat_ok,
            "cat_raw": sval(cell(r, cols.get("cat"))),
            "status_raw": sval(cell(r, cols.get("status"))),
            "status": st,
            "owner": sval(cell(r, cols.get("owner"))),
            "due_raw": cell(r, cols.get("due")),
            "remark": sval(cell(r, cols.get("remark"))),
            "no": sval(cell(r, cols.get("no"))),
            "virt": False,
            "chain": None,
            "carried_from": None,
        }
        rec["hand"] = rec["hand_raw"].strip()
        rec["take"] = rec["take_raw"].strip()
        rec["due"] = parse_date(rec["due_raw"], d.year if d else None)
        recs.append(rec)
    return recs


def session_key(r):
    return (r["date"], r["shift"])


def build_sessions(recs):
    ss, order = {}, []
    for r in recs:
        if r["date"] is None:
            continue
        k = session_key(r)
        if k not in ss:
            ss[k] = {"date": r["date"], "shift": r["shift"], "items": [], "carried": [],
                     "seq": len(order), "hand": "", "take": ""}
            order.append(ss[k])
        s = ss[k]
        s["items"].append(r)
        r["session"] = s
        if not s["hand"] and r["hand"]:
            s["hand"] = r["hand"]
        if not s["take"] and r["take"]:
            s["take"] = r["take"]
    for s in ss.values():
        s["keys"] = sorted({r["shift"] for r in s["items"]})
    order.sort(key=lambda s: (s["date"], shift_rank(s["shift"]), s["seq"]))
    for i, s in enumerate(order):
        s["idx"] = i + 1
    return order


def label(s, with_date=True):
    if s is None:
        return "（未登记）"
    day = f"{s['date']:%Y-%m-%d} " if with_date else ""
    return f"{day}{s['shift']}"


# ---------- 跨班次继承 ----------

SIM_TH = 0.60       # 文字相似度到这个数就算同一件事
PREFIX_TH = 5       # 或者开头 5 个字一样


def same_chain(chain, rec):
    last = chain["items"][-1]
    if chain["cat"] and rec["cat"] and chain["cat"] != rec["cat"]:
        return 0.0
    if rec["no"] and chain["no"]:
        return 1.0 if norm(rec["no"]) == norm(chain["no"]) else 0.0
    a, b = norm(chain["anchor"]), norm(rec["item"])
    la, lb = norm(last["item"]), norm(rec["item"])
    sc = max(similar(a, b), similar(la, lb))
    same_start = prefix_len(a, b) >= PREFIX_TH or prefix_len(la, lb) >= PREFIX_TH
    o1, o2 = name_key(chain["owner"]), name_key(rec["owner"])
    if o1 and o2 and o1 != o2 and not (same_start or sc >= 0.85):
        return 0.0          # 跟进人换了、文字又不像，按新事项算
    if sc < SIM_TH and same_start:
        sc = SIM_TH
    return sc


def link_chains(sessions):
    """把同一个事项在不同班次的行串成一条链；上一班没结的，自动带到下一班。"""
    chains, open_chains = [], []
    for s in sessions:
        mentioned = set()
        for rec in [x for x in s["items"] if not x["virt"]]:
            best, best_sc = None, 0.0
            for ch in open_chains:
                sc = same_chain(ch, rec)
                if sc > best_sc:
                    best, best_sc = ch, sc
            if best is not None and best_sc >= SIM_TH:
                prev = best["items"][-1].get("session")
                best["items"].append(rec)
                rec["chain"] = best
                rec["carried_from"] = prev
                mentioned.add(best["id"])
                if rec["status"] == "done":
                    best["closed_at"] = s
                    open_chains = [c for c in open_chains if c["id"] != best["id"]]
            else:
                ch = {"id": f"Y{len(chains) + 1:02d}", "anchor": rec["item"], "cat": rec["cat"],
                      "owner": rec["owner"], "no": rec["no"], "items": [rec],
                      "origin": s, "closed_at": None}
                rec["chain"] = ch
                rec["carried_from"] = None
                chains.append(ch)
                if rec["status"] != "done":
                    open_chains.append(ch)
                mentioned.add(ch["id"])
        # 上一班还开着、这一班没登记的，自动带过来
        for ch in list(open_chains):
            if ch["id"] in mentioned:
                continue
            last = ch["items"][-1]
            if last["session"] is s or last["session"]["idx"] >= s["idx"]:
                continue
            prev = last["session"]
            new = dict(last)
            new["virt"] = True
            new["session"] = s
            new["row"] = None
            new["chain"] = ch
            new["hand"] = s["hand"]
            new["take"] = s["take"]
            new["carried_from"] = prev
            new["status"] = last["status"]
            ch["items"].append(new)
            s["items"].append(new)
            s["carried"].append(new)
    return chains


# ---------- 检查 ----------

def audit(recs, sessions, cols):
    issues = []

    def add(kind, s, rec, text, fix):
        issues.append({"kind": kind, "session": s, "rec": rec, "text": text, "fix": fix})

    # 1. 日期
    for r in recs:
        if r["date"] is None:
            raw = sval(r["raw_date"]).strip()
            add("date", r.get("session"), r,
                f"第 {r['row']} 行日期{'空着' if not raw else f'写的是「{clip(raw, 14)}」，认不出'}",
                "改成 2026-12-01 这样的年月日；只写「12月1日」没有年份认不出，补上年份")

    # 2. 漏填
    for s in sessions:
        own = [x for x in s["items"] if not x["virt"]]
        if not s["hand"]:
            add("blank", s, None, f"{label(s)} 交班人空着",
                "填上交班人姓名；不填就没法按人统计交接次数，签字也对不上人")
        if not s["take"]:
            add("blank", s, None, f"{label(s)} 接班人空着",
                "填上接班人姓名；交接班必须两个人对得上，接班人不填等于没交接")
        for r in own:
            if not r["status_raw"]:
                add("blank", s, r, f"{label(s)}「{clip(r['item'], 16)}」状态空着",
                    "填「已完成」「未完成」或「待跟进」；没状态的事项没法判断要不要带到下一班")

    # 3. 事项空着
    for r in recs:
        if not r["item"]:
            add("empty_item", r.get("session"), r, f"第 {r['row']} 行事项内容空着",
                "把事写清楚：哪台设备、哪条线、什么现象、怎么处置的；空行请删掉")

    # 4. 状态写法
    for r in recs:
        if r["status_raw"] and r["status"] == "?":
            add("status_word", r.get("session"), r,
                f"状态写的是「{clip(r['status_raw'], 10)}」，认不出是完成还是没完成",
                "统一写「已完成」「未完成」「待跟进」三种之一；「处理中」「进行中」按未完成算，"
                "「OK」「好」「差不多了」这种认不出，改掉才能判断要不要带到下一班")

    # 5. 类别
    for r in recs:
        if not r["cat_ok"] and r["cat_raw"]:
            add("cat", r.get("session"), r,
                f"类别写的是「{clip(r['cat_raw'], 10)}」，按「其他」算",
                "统一写 生产 / 设备 / 安全 / 物料 / 其他，分类统计和交接记录分栏靠它")

    # 6. 同一班次里交班人/接班人不一致
    for s in sessions:
        hands = list(dict.fromkeys(x["hand"] for x in s["items"] if not x["virt"] and x["hand"]))
        takes = list(dict.fromkeys(x["take"] for x in s["items"] if not x["virt"] and x["take"]))
        if len(hands) > 1:
            add("hand_mix", s, None, f"{label(s)} 交班人写了 {len(hands)} 个：{'、'.join(hands[:4])}",
                "一个班次只能有一个交班人；两个人的班请拆成两条班次记录")
        if len(takes) > 1:
            add("hand_mix", s, None, f"{label(s)} 接班人写了 {len(takes)} 个：{'、'.join(takes[:4])}",
                "一个班次只能有一个接班人；交接要一对一签字")

    # 7. 姓名写法
    groups = {}
    for r in recs:
        for role in ("hand", "take"):
            nm = r[role]
            if nm:
                groups.setdefault(name_key(nm), set()).add(nm)
    for k, raws in groups.items():
        if len(raws) > 1:
            add("name", None, None, f"同一个人写成了 {len(raws)} 种：{'、'.join(sorted(raws)[:4])}",
                "统一成一种写法（前后不要留空格、不要用全角空格），改完重跑；统计已按同一人合并")

    # 8. 重复登记（同一班次内）
    for s in sessions:
        seen = {}
        for r in s["items"]:
            if r["virt"] or not r["item"]:
                continue
            k = norm(r["item"])
            for k2, lst in list(seen.items()):
                if similar(k, k2) >= 0.80:
                    lst.append(r)
                    break
            else:
                seen[k] = [r]
        for lst in seen.values():
            if len(lst) < 2:
                continue
            rows = "、".join(str(x["row"]) for x in lst if x["row"])
            add("dup", s, lst[0],
                f"{label(s)}「{clip(lst[0]['item'], 18)}」登记了 {len(lst)} 行（第 {rows} 行）",
                "同一班次里同一件事只登记一行；拆成两行会让未完成率和待跟进清单重复计数")

    # 9. 异常没有跟进人
    for s in sessions:
        for r in s["items"]:
            if r["virt"]:
                continue
            if r["status"] != "open" or r["owner"]:
                continue
            if is_exception(r):
                add("no_owner", s, r,
                    f"{label(s)}「{clip(r['item'], 18)}」没填跟进人",
                    "异常和未完成的事必须落到人：填跟进人，再填截止日，否则没人负责就不会有人处理")

    # 10. 状态和备注矛盾
    for s in sessions:
        for r in s["items"]:
            if r["virt"]:
                continue
            rem = norm(r["remark"])
            pend = [w for w in PENDING_HINTS if norm(w) in rem]
            done = [w for w in DONE_HINTS if norm(w) in rem]
            if r["status"] == "done" and pend:
                add("contradict", s, r,
                    f"{label(s)}「{clip(r['item'], 16)}」状态写已完成，备注却写着「{clip(r['remark'], 14)}」",
                    "多半是还没完成：状态改成「未完成」或「待跟进」，填上跟进人和截止日；"
                    "真完成了就把备注改成处置结果（如「配件已更换，试机正常」）")
            elif r["status"] == "open" and done and not pend:
                add("contradict", s, r,
                    f"{label(s)}「{clip(r['item'], 16)}」状态还没结，备注却写着「{clip(r['remark'], 14)}」",
                    "备注说已经处理完了：状态改成「已完成」并写清处置结果，别一直挂在待跟进上")

    # 11. 截止日
    ref = max((s["date"] for s in sessions), default=None)
    for s in sessions:
        for r in s["items"]:
            if r["virt"] or r["status"] != "open":
                continue
            if r["due_raw"] not in (None, "") and r["due"] is None:
                add("due", s, r,
                    f"{label(s)}「{clip(r['item'], 16)}」截止日写的是「{clip(sval(r['due_raw']), 12)}」，认不出",
                    "写成 2026-12-05 这样的日期，或者直接写「无」；认不出的截止日排不进跟进清单")
            elif r["due"] and ref and r["due"] < ref and is_chain_last(r):
                add("due", s, r,
                    f"{label(s)}「{clip(r['item'], 16)}」截止日 {r['due']:%m-%d} 已过 "
                    f"{(ref - r['due']).days} 天还没结",
                    "改成新的截止日，或者当班处理完标「已完成」；过期的会排在待跟进清单最前面")

    # 12. 时间断档
    dates = sorted({s["date"] for s in sessions})
    by_date = {}
    for s in sessions:
        by_date.setdefault(s["date"], []).append(s)
    for a, b in zip(dates, dates[1:]):
        if (b - a).days >= 2:
            prev = by_date[a][-1]
            nxt = by_date[b][0]
            miss = (b - a).days - 1
            add("gap", nxt, None,
                f"{label(prev)} → {label(nxt)}，中间隔了 {(b - a).days} 天（{miss} 天没有记录）",
                "补上漏记的班次；确实是停产、放假、停机检修的，单独记一条「停产」班次说明原因，"
                "别让记录断着——断档的班次出事时说不清")

    # 13. 缺班
    sets = {}
    for d, ss in by_date.items():
        sets[d] = frozenset(shift_rank(s["shift"]) for s in ss)
    if len(by_date) >= 2:
        cnt = {}
        for d, k in sets.items():
            cnt[k] = cnt.get(k, 0) + 1
        typical = max(cnt.items(), key=lambda kv: (kv[1], len(kv[0])))[0]
        for d in dates:
            if sets[d] == typical:
                continue
            have = {shift_rank(s["shift"]) for s in by_date[d]}
            miss = typical - have
            if not miss:
                continue
            names = []
            for r in miss:
                hit = next((s["shift"] for s in sessions if shift_rank(s["shift"]) == r), f"第 {r} 班")
                names.append(hit)
            got = "、".join(s["shift"] for s in by_date[d])
            add("missing_shift", by_date[d][0], None,
                f"{d:%Y-%m-%d} 只记了 {got}，少了 {'、'.join(dict.fromkeys(names))}",
                "把缺的那一班补上（哪怕写「本班无异常」）；确实没排这一班的，在班次名里写清，"
                "不然按班次看会以为漏记了")

    return issues


def is_chain_last(rec):
    """同一条链只在最近那一行提一次，免得一件事在几个班次里各报一遍。"""
    ch = rec.get("chain")
    if not ch:
        return True
    real = [x for x in ch["items"] if not x["virt"]]
    return bool(real) and real[-1] is rec


def kind_label(kind):
    return dict((k, s) for k, _, s in KINDS).get(kind, kind)


def kind_level(kind):
    return dict((k, lv) for k, lv, _ in KINDS).get(kind, "✘")


def issue_count(issues):
    return (sum(1 for i in issues if kind_level(i["kind"]) == "✘"),
            sum(1 for i in issues if kind_level(i["kind"]) == "⚠"))


def print_issues(issues, limit=8):
    for key, lv, lab in KINDS:
        items = [i for i in issues if i["kind"] == key]
        if not items:
            continue
        print(f"\n{lv} {lab}（{len(items)} 条）")
        for it in items[:limit]:
            print(f"  · {it['text']}")
            print(f"      → {it['fix']}")
        if len(items) > limit:
            print(f"  …另有 {len(items) - limit} 条，改完这几条重跑一遍")


# ---------- 汇总 ----------

def open_chains(ctx):
    out = []
    for ch in ctx["chains"]:
        last = ch["items"][-1]
        if last["status"] != "open":
            continue
        out.append(ch)
    return out


def follow_rows(ctx):
    ref = ctx["ref_date"]
    rows = []
    for ch in open_chains(ctx):
        last = ch["items"][-1]
        first = ch["items"][0]
        due = last["due"] or first["due"]
        late = (ref - due).days if (due and ref and due < ref) else None
        rows.append({
            "id": ch["id"], "item": last["item"], "cat": last["cat"] or "其他",
            "status": last["status_raw"] or "未完成", "owner": last["owner"],
            "due": due, "late": late,
            "first": first["session"],
            "last": ([x for x in ch["items"] if not x["virt"]] or [last])[-1]["session"],
            "n": len(ch["items"]), "remark": last["remark"],
            "auto": last["virt"],
        })

    def key(x):
        return (0 if x["owner"] else 1, name_key(x["owner"]),
                0 if x["due"] else 1, x["due"] or date.min,
                x["first"]["date"] if x["first"] else date.min, x["id"])

    rows.sort(key=key)
    return rows


def people(ctx):
    """交接次数按班次算（同一班次多行只算一次）；未完成率按本人交班时登记的事项算。"""
    per = {}

    def ent(nm):
        return per.setdefault(name_key(nm), {"name": nm, "hand": 0, "take": 0, "items": 0,
                                             "done": 0, "open": 0, "rate": None, "overdue": 0})

    for s in ctx["sessions"]:
        if s["hand"]:
            ent(s["hand"])["hand"] += 1
        if s["take"]:
            ent(s["take"])["take"] += 1
        for r in s["items"]:
            if r["virt"]:
                continue
            nm = r["hand"] or s["hand"]
            if not nm:
                continue
            e = ent(nm)
            e["items"] += 1
            e["open" if r["status"] == "open" else "done"] += 1
    for e in per.values():
        e["rate"] = (e["open"] / e["items"]) if e["items"] else None
    late_by = {}
    for x in follow_rows(ctx):
        if x["owner"] and x["late"]:
            late_by[name_key(x["owner"])] = late_by.get(name_key(x["owner"]), 0) + 1
    for k, e in per.items():
        e["overdue"] = late_by.get(k, 0)
    return sorted(per.values(), key=lambda e: (-e["hand"], -e["take"], e["name"]))


def cat_stats(ctx):
    agg = {}
    for s in ctx["sessions"]:
        for r in s["items"]:
            if r["virt"]:
                continue
            e = agg.setdefault(r["cat"] or "其他", {"cat": r["cat"] or "其他", "n": 0,
                                                   "done": 0, "open": 0, "unknown": 0,
                                                   "exc": 0})
            e["n"] += 1
            if r["status"] == "done":
                e["done"] += 1
            elif r["status"] == "open":
                e["open"] += 1
            else:
                e["unknown"] += 1
            if is_exception(r):
                e["exc"] += 1
    order = {c: i for i, c in enumerate(CATS)}
    return sorted(agg.values(), key=lambda e: (order.get(e["cat"], 9), e["cat"]))


def context(f, sheet, recs, sessions, chains):
    dates = [s["date"] for s in sessions]
    ref = max(dates) if dates else None
    vals = {"src": f"{f.name}（工作表「{sheet}」）", "recs": recs, "sessions": sessions,
            "chains": chains, "ref_date": ref, "a": min(dates) if dates else None,
            "b": ref, "ndays": len({s["date"] for s in sessions}) if dates else 0,
            "nshift": len(sessions)}
    return vals


# ---------- Excel ----------

def sheet_head(ws, head, widths, row=1):
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.row_dimensions[row].height = 28


def title(ws, text, span=8, size=14):
    from openpyxl.styles import Font
    ws["A1"] = text
    ws["A1"].font = Font(bold=True, size=size)
    if span > 1:
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=span)
    ws.row_dimensions[1].height = 26


def write_follow_xlsx(out, rows, ctx):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    thin = Side(style="thin", color="B4B4B4")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    wb = Workbook()
    ws = wb.active
    ws.title = "待跟进清单"
    title(ws, "待跟进清单（未完成 / 待跟进，按跟进人和截止日排）", 10)
    ws["A2"] = (f"来源：{ctx['src']}　按最后一个班次 {ctx['ref_date']:%Y-%m-%d} 算　"
                f"共 {len(rows)} 项，其中逾期 {sum(1 for x in rows if x['late'])} 项，"
                f"没填跟进人 {sum(1 for x in rows if not x['owner'])} 项")
    ws["A2"].font = Font(size=10, color="555555")
    head = ["序号", "编号", "交接事项", "类别", "状态", "跟进人", "截止日", "逾期天数",
            "首次登记", "最近登记", "连续班次", "备注"]
    sheet_head(ws, head, [6, 7, 34, 8, 9, 10, 11, 9, 16, 16, 9, 26], row=4)
    r = 5
    for i, x in enumerate(rows, 1):
        vals = [i, x["id"], x["item"], x["cat"], x["status"], x["owner"] or "（没填）",
                x["due"], x["late"] if x["late"] is not None else "",
                label(x["first"]) if x["first"] else "",
                label(x["last"]) if x["last"] else "",
                x["n"], clip(x["remark"], 40)]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.border = border
            c.alignment = Alignment(vertical="center", wrap_text=(j in (3, 12)))
            if j == 7 and v:
                c.number_format = "yyyy-mm-dd"
        if not x["owner"]:
            ws.cell(r, 6).fill = PatternFill("solid", fgColor=BAD_FILL)
            ws.cell(r, 6).value = "没填跟进人"
        if x["late"]:
            ws.cell(r, 8).fill = PatternFill("solid", fgColor=BAD_FILL)
        elif x["auto"]:
            ws.cell(r, 11).fill = PatternFill("solid", fgColor=WARN_FILL)
        r += 1
    if not rows:
        ws.cell(5, 1, "没有未完成或待跟进的事项。")
    ws.freeze_panes = "C5"

    ws = wb.create_sheet("逾期和缺跟进人")
    title(ws, "要马上处理的：逾期、没填跟进人", 6)
    head = ["序号", "编号", "交接事项", "问题", "跟进人", "截止日"]
    sheet_head(ws, head, [6, 7, 36, 26, 12, 12], row=3)
    r = 4
    n = 0
    for x in rows:
        why = []
        if x["late"]:
            why.append(f"逾期 {x['late']} 天")
        if not x["owner"]:
            why.append("没填跟进人")
        if not why:
            continue
        n += 1
        for j, v in enumerate([n, x["id"], x["item"], "、".join(why), x["owner"] or "（没填）", x["due"]], 1):
            c = ws.cell(r, j, v)
            c.border = border
            if j == 6 and v:
                c.number_format = "yyyy-mm-dd"
        r += 1
    if not n:
        ws.cell(4, 1, "没有逾期的，跟进人都填了。")
    ws.freeze_panes = "A4"
    wb.save(str(out))


def write_team_xlsx(out, ctx):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    thin = Side(style="thin", color="B4B4B4")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    wb = Workbook()

    # --- 按人汇总 ---
    ws = wb.active
    ws.title = "按人汇总"
    title(ws, "班组汇总·按人", 8)
    ws["A2"] = (f"来源：{ctx['src']}　{ctx['ndays']} 天 {ctx['nshift']} 个班次　"
                f"交接次数按班次算（同一班次多行只算一次）")
    ws["A2"].font = Font(size=10, color="555555")
    head = ["姓名", "交班次数", "接班次数", "交班事项", "未完成/待跟进", "未完成率", "逾期项", "说明"]
    sheet_head(ws, head, [12, 11, 11, 11, 14, 11, 9, 30], row=4)
    r = 5
    ppl = people(ctx)
    for e in ppl:
        note = []
        if not e["hand"] and e["take"]:
            note.append("只接班、没交班")
        if not e["take"] and e["hand"]:
            note.append("只交班、没接班")
        if e["overdue"]:
            note.append(f"有 {e['overdue']} 项逾期")
        if e["rate"] is not None and e["rate"] >= 0.5:
            note.append("交班时一半以上没结，看看是不是手上压太多")
        vals = [e["name"], e["hand"], e["take"], e["items"], e["open"],
                fmt_pct(e["rate"]), e["overdue"], "；".join(note)]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.border = border
            if j in (2, 3, 4, 5, 7):
                c.alignment = Alignment(horizontal="center")
            if j == 6:
                c.alignment = Alignment(horizontal="right", vertical="center")
            if j == 8:
                c.alignment = Alignment(wrap_text=True, vertical="center")
        if e["rate"] is not None and e["rate"] >= 0.5:
            ws.cell(r, 6).fill = PatternFill("solid", fgColor=WARN_FILL)
        r += 1
    tot_items = sum(e["items"] for e in ppl)
    tot_open = sum(e["open"] for e in ppl)
    for j, v in enumerate(["合计", sum(e["hand"] for e in ppl), sum(e["take"] for e in ppl),
                           tot_items, tot_open,
                           fmt_pct((tot_open / tot_items) if tot_items else None),
                           sum(e["overdue"] for e in ppl), ""], 1):
        c = ws.cell(r, j, v)
        c.font = Font(bold=True)
        c.border = border
    ws.freeze_panes = "A5"

    # --- 按班次 ---
    ws = wb.create_sheet("按班次")
    title(ws, "班组汇总·按班次（一班一行）", 10)
    head = ["序号", "日期", "星期", "班次", "交班人", "接班人", "事项数", "已完成", "未完成/待跟进",
            "异常数", "承接来的"]
    sheet_head(ws, head, [6, 12, 7, 10, 11, 11, 8, 8, 14, 8, 9], row=3)
    r = 4
    for s in ctx["sessions"]:
        own = [x for x in s["items"] if not x["virt"]]
        vals = [s["idx"], s["date"], wd_cn(s["date"]), s["shift"], s["hand"] or "（没填）",
                s["take"] or "（没填）", len(own),
                sum(1 for x in own if x["status"] == "done"),
                sum(1 for x in own if x["status"] == "open"),
                sum(1 for x in own if is_exception(x)), len(s["carried"])]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.border = border
            if j == 2:
                c.number_format = "yyyy-mm-dd"
        if not s["take"]:
            ws.cell(r, 6).fill = PatternFill("solid", fgColor=BAD_FILL)
        if not s["hand"]:
            ws.cell(r, 5).fill = PatternFill("solid", fgColor=BAD_FILL)
        r += 1
    ws.freeze_panes = "A4"

    # --- 按类别 ---
    ws = wb.create_sheet("按类别")
    title(ws, "班组汇总·按类别", 6)
    head = ["类别", "事项数", "已完成", "未完成/待跟进", "状态认不出", "其中异常"]
    sheet_head(ws, head, [12, 10, 10, 14, 12, 10], row=3)
    r = 4
    for e in cat_stats(ctx):
        vals = [e["cat"], e["n"], e["done"], e["open"], e["unknown"], e["exc"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.border = border
        r += 1
    ws.freeze_panes = "A4"

    # --- 明细 ---
    ws = wb.create_sheet("明细")
    title(ws, "明细（原表 + 编号 + 承接标记）", 12)
    head = ["编号", "日期", "班次", "交班人", "接班人", "类别", "交接事项", "状态", "跟进人",
            "截止日", "承接自", "备注"]
    sheet_head(ws, head, [7, 11, 9, 10, 10, 7, 32, 8, 9, 11, 14, 24], row=3)
    r = 4
    for s in ctx["sessions"]:
        for it in s["items"]:
            cf = it.get("carried_from")
            vals = [it["chain"]["id"] if it["chain"] else "", s["date"], s["shift"],
                    it["hand"] or s["hand"], it["take"] or s["take"], it["cat"] or "",
                    it["item"], it["status_raw"] or "（空）", it["owner"], it["due"],
                    label(cf) if cf else "", clip(it["remark"], 40)]
            for j, v in enumerate(vals, 1):
                c = ws.cell(r, j, v)
                c.border = border
                if j == 2:
                    c.number_format = "yyyy-mm-dd"
                if j == 10 and v:
                    c.number_format = "yyyy-mm-dd"
            if it["virt"]:
                for j in range(1, 13):
                    ws.cell(r, j).fill = PatternFill("solid", fgColor=WARN_FILL)
            r += 1
    ws.freeze_panes = "D4"
    wb.save(str(out))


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
        st = self.d.styles["Normal"]
        st.font.name = "宋体"
        st.font.size = None

    def run(self, p, text, size=10.5, font="宋体", bold=False, color=None):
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

    def p(self, text="", size=10.5, font="宋体", bold=False, center=False, before=0, after=2,
          color=None):
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.shared import Pt
        q = self.d.add_paragraph()
        f = q.paragraph_format
        f.line_spacing = 1.3
        f.space_before, f.space_after = Pt(before), Pt(after)
        if center:
            q.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if text:
            self.run(q, text, size, font, bold, color)
        return q

    def bullet(self, text, size=10):
        from docx.shared import Pt
        q = self.p(f"· {text}", size, after=1)
        q.paragraph_format.left_indent = Pt(12)
        q.paragraph_format.first_line_indent = Pt(-9)
        return q

    def h(self, text, size=12):
        q = self.p(text, size, "黑体", True, before=8, after=3)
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
        self.p(after=2)
        return t

    def page_break(self):
        self.d.add_page_break()

    def save(self, out):
        self.d.save(str(out))


def shift_docx(out, ctx):
    d = Doc()
    a, b = ctx["a"], ctx["b"]
    rows = follow_rows(ctx)
    issues = ctx.get("issues") or []
    nbad, nwarn = issue_count(issues)
    allrecs = [x for s in ctx["sessions"] for x in s["items"] if not x["virt"]]
    n_open = sum(1 for x in allrecs if x["status"] == "open")

    # 封面
    d.p("交接班记录", 22, "黑体", True, center=True, before=60, after=6)
    d.p(f"{a:%Y 年 %m 月 %d 日} ~ {b:%Y 年 %m 月 %d 日}", 13, center=True, after=18)
    people_list = [e["name"] for e in people(ctx)]
    info = [
        ["统计期间", f"{a:%Y-%m-%d} ~ {b:%Y-%m-%d}（{ctx['ndays']} 天）"],
        ["班次数", f"{ctx['nshift']} 个"],
        ["交接事项", f"{len(allrecs)} 条，其中未完成/待跟进 {n_open} 条"],
        ["交接人员", "、".join(people_list) or "—"],
        ["待跟进", f"{len(rows)} 项（明细见《待跟进清单.xlsx》）"],
    ]
    d.table(None, info, [3.2, 12.4], size=10)
    d.p()
    d.p("说明", 11, "黑体", True, before=6, after=2)
    d.bullet("每个班次一页：本班情况、异常和处置、未完成事项、设备运行、物料和工具交接、双方签字。")
    d.bullet("「承接自」写的是上一班（把这件事交给你那一班）；标灰底的是上一班没结、本班没登记，自动带过来的。")
    d.bullet("状态和备注对不上的、没填跟进人的，先按《待跟进清单》核实再签字。")
    if nbad or nwarn:
        d.bullet(f"本批记录还有 ✘ {nbad} 条、⚠ {nwarn} 条数据问题，建议先跑 check 改完再打印签字。")
    d.p()
    d.p(DISCLAIM, 9, color=(110, 110, 110))

    # 每班一页
    for s in ctx["sessions"]:
        d.page_break()
        d.p(f"{s['date']:%Y 年 %m 月 %d 日}　{s['shift']}", 16, "黑体", True, center=True, after=4)
        d.p("交 接 班 记 录", 11, center=True, after=8)
        head = [["日期", f"{s['date']:%Y-%m-%d}", "星期", wd_cn(s["date"])],
                ["班次", s["shift"], "交接序号", f"第 {s['idx']} 班 / 共 {ctx['nshift']} 班"],
                ["交班人", s["hand"] or "（没填）", "接班人", s["take"] or "（没填）"]]
        d.table(None, head, [2.6, 5.4, 2.6, 5.0], size=10)

        own = [x for x in s["items"] if not x["virt"]]
        carried = s["carried"]

        # 一、本班情况
        d.h("一、本班情况")
        normals = [x for x in own
                   if not is_exception(x) and x["cat"] not in ("设备", "物料")]
        if normals:
            for x in normals:
                tail = f"（{x['status_raw'] or '状态没填'}）"
                if x["remark"]:
                    tail += f"　{x['remark']}"
                d.bullet(f"{x['item']}{tail}")
        else:
            d.bullet("本班没有登记生产和其他事项。")

        # 二、异常和处置
        d.h("二、异常和处置")
        exc = [x for x in s["items"] if is_exception(x)]
        if exc:
            rows2 = [[x["item"], x["cat"] or "其他", x["status_raw"] or "（没填）",
                      x["owner"] or "（没填）", clip(x["remark"], 40) or "—"] for x in exc]
            d.table(["事项", "类别", "状态", "跟进人", "处置 / 备注"], rows2,
                    [6.6, 1.8, 2.2, 2.2, 4.2], size=9)
        else:
            d.bullet("本班无异常，设备运行正常。")

        # 三、未完成事项
        d.h("三、未完成事项（交接给下一班）")
        todo = [x for x in s["items"] if x["status"] == "open"]
        if todo:
            rows3 = []
            for x in todo:
                cf = x.get("carried_from")
                if x["virt"]:
                    origin = f"承接自 {label(cf)}（上一班未结，本班未登记处理情况）"
                elif cf is not None:
                    origin = f"承接自 {label(cf)}"
                else:
                    origin = "本班新发生"
                rows3.append([x["chain"]["id"] if x["chain"] else "", x["item"],
                              x["owner"] or "（没填）",
                              f"{x['due']:%Y-%m-%d}" if x["due"] else "—",
                              origin])
            d.table(["编号", "未完成事项", "跟进人", "要求完成", "来历"], rows3,
                    [1.4, 7.0, 2.0, 2.4, 4.2], size=9)
        else:
            d.bullet("本班事项全部完成，没有要交下去的。")
        if carried:
            d.p(f"注：本班有 {len(carried)} 项是从上一班自动带过来的，本班未登记处理情况，"
                f"接班时请当场核实。", 9, color=(140, 90, 0))

        # 四、设备运行
        d.h("四、设备运行")
        devs = [x for x in s["items"] if x["cat"] == "设备"]
        if devs:
            for x in devs:
                tail = f"——{x['status_raw'] or '状态没填'}"
                if x["remark"]:
                    tail += f"，{x['remark']}"
                d.bullet(f"{x['item']}{tail}")
        else:
            d.bullet("本班设备运行正常，无异常记录。")

        # 五、物料和工具交接
        d.h("五、物料和工具交接")
        mats = [x for x in s["items"] if x["cat"] == "物料"]
        if mats:
            for x in mats:
                tail = f"——{x['status_raw'] or '状态没填'}"
                if x["remark"]:
                    tail += f"，{x['remark']}"
                d.bullet(f"{x['item']}{tail}")
        else:
            d.bullet("本班无物料、工具交接。")

        # 六、签字
        d.h("六、双方签字")
        d.p()
        d.p(f"交班人（签字）：＿＿＿＿＿＿＿＿　　接班人（签字）：＿＿＿＿＿＿＿＿", 11)
        d.p()
        d.p(f"日　　期：＿＿＿＿年＿＿月＿＿日　　交接时间：＿＿时＿＿分", 11)
        d.p()
        d.p("本班记录已核对，未完成事项已当面交代清楚。", 9, color=(110, 110, 110))

    d.save(out)


# ---------- 读入 ----------

def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".txt", ".md")
    if f.suffix.lower() in (".txt", ".md"):
        recs, sheet, stat = parse_text(f)
        cols = {k: i for i, k in enumerate(FIELD_ORDER)}
        return f, sheet, cols, recs, stat
    rows, sheet = read_book(f, getattr(a, "sheet", None))
    hit = detect_header(rows)
    if not hit:
        raise hk.UserError(no_header_msg(f.name))
    hrow, cols = hit
    miss = [NEED[k] for k in REQUIRED if k not in cols]
    if miss:
        raise hk.UserError("没认出 " + "；".join(miss) + "。表头放在前几行、别合并单元格；"
                           "没有表可以先跑 sample 造一份示例。")
    recs = parse_records(rows, hrow, cols)
    if not recs:
        raise hk.UserError(f"{f.name} 里表头在第 {hrow + 1} 行，下面一条事项都没有。"
                           f"一行写一条交接事项；没有表先跑 sample。")
    return f, sheet, cols, recs, {"hrow": hrow}


def parse_text(f):
    """交接记录 txt/md：以 # 开头的行是班次（日期 班次 交班人 接班人），其余行一条事项。"""
    text = f.read_text(encoding="utf-8-sig")
    rows, cur, stat = [], None, {"sessions": 0, "bad": []}
    for ln, line in enumerate(text.splitlines(), 1):
        raw = line.strip()
        if not raw or raw.startswith("<!--") or raw.startswith(">"):
            continue
        if raw.startswith("|") and set(raw) <= set("|-: "):
            continue
        if raw.startswith("#"):
            body = raw.lstrip("#").strip()
            if not body:
                continue
            m_h = re.search(r"交班[人]?\s*[：:]\s*(\S+)", body)
            m_t = re.search(r"接班[人]?\s*[：:]\s*(\S+)", body)
            hands = m_h.group(1) if m_h else ""
            takes = m_t.group(1) if m_t else ""
            body = re.sub(r"(交班[人]?|接班[人]?)\s*[：:]\s*\S+", " ", body)
            body = body.replace("→", " ").replace("->", " ").strip()
            toks = [t for t in re.split(r"[\s|｜]+", body) if t]
            d = parse_date(toks[0]) if toks else None
            if d is None:
                stat["bad"].append((ln, raw, "开头不是日期，改成「# 2026-12-01 白班 张三 李四」"))
                cur = None
                continue
            shift = toks[1] if len(toks) > 1 else "未写班次"
            if not hands and len(toks) > 2:
                hands = toks[2]
            if not takes and len(toks) > 3:
                takes = toks[3]
            cur = {"date": d, "shift": shift, "hand": hands, "take": takes}
            stat["sessions"] += 1
            continue
        body = raw.lstrip("-*+ ").strip().strip("|").strip()
        if not body:
            continue
        if body.startswith("#") or body.startswith("班次"):
            continue
        parts = [x.strip() for x in re.split(r"[|｜]", body)]
        if cur is None:
            stat["bad"].append((ln, raw, "这一行前面没有班次行（以 # 开头的行）"))
            continue
        if len(parts) < 2:
            stat["bad"].append((ln, raw, "一条事项至少要有「类别｜事项」，用 ｜ 或 | 隔开"))
            continue
        cat_raw, item = parts[0], parts[1]
        status_raw = parts[2] if len(parts) > 2 else ""
        owner = parts[3] if len(parts) > 3 else ""
        due = parts[4] if len(parts) > 4 else ""
        remark = "；".join(x for x in parts[5:] if x) if len(parts) > 5 else ""
        cat, cat_ok = cat_kind(cat_raw)
        st, _ = status_kind(status_raw)
        rows.append([cur["date"], cur["shift"], cur["hand"], cur["take"], item, cat_raw,
                     status_raw, owner, due, remark, ""])
    if not rows:
        raise hk.UserError(f"{f.name} 里没读到交接事项。格式：先写「# 2026-12-01 白班 张三 李四」"
                           f"做班次行，下面每行一条「类别｜事项｜状态｜跟进人｜截止日」。")
    cols = {k: i for i, k in enumerate(FIELD_ORDER)}
    recs = parse_records(rows, -1, cols)
    for r, raw in zip(recs, rows):
        r["raw_date"] = raw[0]
    return recs, f.stem, stat


def no_rows_msg(f, stat):
    bad = stat.get("bad") or []
    if bad:
        head = "；".join(f"第 {ln} 行：{why}" for ln, _, why in bad[:3])
        return f"{f.name} 里有 {len(bad)} 行没认出来：{head}"
    return f"{f.name} 里没有能用的交接事项。"


def context_or_fail(f, sheet, recs, stat):
    bad = stat.get("bad") if isinstance(stat, dict) else None
    sessions = build_sessions(recs)
    if not sessions:
        raise hk.UserError(no_rows_msg(f, stat or {}))
    chains = link_chains(sessions)
    return context(f, sheet, recs, sessions, chains), bad


def cmd_check(a):
    f, sheet, cols, recs, stat = load(a)
    ctx, bad = context_or_fail(f, sheet, recs, stat)
    issues = audit(recs, ctx["sessions"], cols)
    ctx["issues"] = issues
    print(f"检查：{f.name}（{sheet}）　{len(ctx['sessions'])} 个班次、{len(recs)} 条事项")
    print(f"范围：{ctx['a']:%Y-%m-%d} 至 {ctx['b']:%Y-%m-%d}，{ctx['ndays']} 天 "
          f"{ctx['nshift']} 班，{len(people(ctx))} 人")
    print("认出：" + "、".join(FIELD_CN[k] for k in FIELD_ORDER if k in cols))
    if bad:
        print(f"\n✘ 文字格式问题（{len(bad)} 行）")
        for ln, raw, why in bad[:6]:
            print(f"  · 第 {ln} 行「{clip(raw, 30)}」：{why}")
    miss = [FIELD_CN[k] for k in ("shift", "hand", "take", "cat", "owner") if k not in cols]
    if miss:
        print("提示：没认出 " + "、".join(miss) + " 列，" + "；".join(
            x for x in ("按班次分页要靠「班次」" if "班次" in miss else "",
                        "按人统计要靠「交班人」「接班人」" if ("交班人" in miss or "接班人" in miss) else "",
                        "分类统计要靠「类别」" if "类别" in miss else "",
                        "待跟进清单要靠「跟进人」" if "跟进人" in miss else "") if x))
    if not issues:
        print("\n没发现问题：班次连着、漏填没有、未完成事项都有跟进人，可以直接出记录。")
    else:
        print_issues(issues)
    nbad, nwarn = issue_count(issues)
    print(f"\n汇总：{ctx['nshift']} 个班次、{len(recs)} 条事项；✘ {nbad} 条，⚠ {nwarn} 条；"
          f"待跟进 {len(follow_rows(ctx))} 项")
    if nbad:
        print("先改 ✘ 的再出记录：时间断档和漏填的班次，签字之后最难补。")
    elif issues:
        print("只有提醒项，不影响出数；出记录前顺手改掉更干净。")
    return 0


def cmd_handover(a):
    f, sheet, cols, recs, stat = load(a)
    ctx, bad = context_or_fail(f, sheet, recs, stat)
    ctx["issues"] = audit(recs, ctx["sessions"], cols)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    docx = hk.new_path(out_dir / "交接班记录.docx")
    foll = hk.new_path(out_dir / "待跟进清单.xlsx")
    team = hk.new_path(out_dir / "班组汇总.xlsx")
    rows = follow_rows(ctx)
    shift_docx(docx, ctx)
    write_follow_xlsx(foll, rows, ctx)
    write_team_xlsx(team, ctx)

    allrecs = [x for s in ctx["sessions"] for x in s["items"] if not x["virt"]]
    n_open = sum(1 for x in allrecs if x["status"] == "open")
    print(f"读表：{f.name}（{sheet}）　{ctx['nshift']} 个班次、{len(allrecs)} 条事项")
    print(f"范围：{ctx['a']:%Y-%m-%d} 至 {ctx['b']:%Y-%m-%d}，{ctx['ndays']} 天，"
          f"{len(people(ctx))} 人")
    print("\n每班一行：")
    tb = []
    for s in ctx["sessions"]:
        own = [x for x in s["items"] if not x["virt"]]
        tb.append([f"{s['date']:%m-%d}", s["shift"], s["hand"] or "（空）", s["take"] or "（空）",
                   len(own), sum(1 for x in own if x["status"] == "open"), len(s["carried"])])
    print_table(["日期", "班次", "交班", "接班", "事项", "未结", "承接"], tb)
    print(f"\n未完成/待跟进 {n_open} 条，结转 {len(rows)} 项"
          + ("（按跟进人和截止日排，见待跟进清单.xlsx）" if rows else ""))
    if bad:
        print(f"文字格式：{len(bad)} 行没认出来（跑 check 看是哪几行）")
    nbad, nwarn = issue_count(ctx["issues"])
    if nbad or nwarn:
        print(f"数据问题：✘ {nbad} 条、⚠ {nwarn} 条（先跑 check 看怎么补，补完再出一遍）")
    print("\n已生成：")
    print(f"  {docx}")
    print(f"    {ctx['nshift']} 页（一班一页）：本班情况、异常和处置、未完成事项、设备运行、"
          "物料和工具交接、双方签字")
    print(f"  {foll}（待跟进清单、逾期和缺跟进人）")
    print(f"  {team}（按人汇总、按班次、按类别、明细）")
    print("\n下一步：把「待跟进清单」发给各跟进人认领，打印交接班记录让双方签字。")
    print("\n" + DISCLAIM)
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()

    today = date.today()
    d1, d2, d3 = today - timedelta(days=2), today - timedelta(days=1), today
    d4 = d3 + timedelta(days=2)

    rows = [
        # (日期, 班次, 交班, 接班, 类别, 事项, 状态, 跟进人, 截止日, 备注)
        (d1, "白班", "张三", "李四", "生产", "3 号线完成产量 1200 件，良品率 98.6%", "已完成", "", None, ""),
        (d1, "白班", "张三", "李四", "设备", "2 号注塑机异响，已报修", "待跟进", "王五", d4, "厂家已受理，等配件"),
        (d1, "白班", "张三", "李四", "安全", "消防栓压力不足，已报修", "未完成", "", d2, "要求当班处理"),
        (d1, "白班", "张三", "李四", "物料", "原料 A 剩 3 袋，扳手 2 把已移交", "已完成", "", None, ""),
        (d1, "夜班", "李四", "王五", "生产", "夜班产量 980 件，2 号线换模 1 次", "已完成", "", None, ""),
        (d1, "夜班", "李四", "王五", "设备", "2 号注塑机异响，等厂家配件", "未完成", "王五", d4, "等配件到货"),
        (d1, "夜班", "李四", "王五", "安全", "消防通道堆料已清理", "已完成", "", None, ""),
        (d2, "白班", "王五", "赵六", "生产", "3 号线产量 1150 件", "已完成", "", None, ""),
        (d2, "白班", "王五", "赵六", "设备", "2 号注塑机配件未到，先降速运行", "未完成", "王五", d4, "等配件"),
        (d2, "白班", "王五", "赵六", "物料", "包材 B 到货 200 箱，已入库", "已完成", "", None, "等质检确认"),
        (d2, "白班", "王五", "赵六", "其他", "新员工刘洋进场培训 1 小时", "已完成", "", None, ""),
        (d2, "夜班", "赵六", "张三", "生产", "夜班产量 1010 件", "已完成", "", None, ""),
        (d2, "夜班", "赵六", "张三", "安全", "配电房温度偏高，已开窗降温", "待跟进", "赵六", d3, "明早复测"),
        (d2, "夜班", "赵六", "张三", "物料", "擦机布领用 2 包", "已完成", "", None, ""),
        (d3, "白班", "张三", "李四", "生产", "3 号线产量 1180 件", "已完成", "", None, ""),
        (d3, "白班", "张三", "李四", "设备", "2 号注塑机配件到货，已更换，运行正常", "已完成", "王五", None, "试机 1 小时无异常"),
        (d3, "白班", "张三", "李四", "物料", "3 号线模具需返厂修磨", "未完成", "李四", d4, "等模具班安排"),
        (d3, "夜班", "李四", "", "生产", "夜班产量 990 件", "已完成", "", None, ""),
        (d3, "夜班", "李四", "", "物料", "包材 B 领用 30 箱", "已完成", "", None, ""),
    ]

    wb = Workbook()
    ws = wb.active
    ws.title = "交接班"
    ws["A1"] = "示例交接班记录（人名、数字都是编的，只用来试 check / handover）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["日期", "班次", "交班人", "接班人", "类别", "交接事项", "状态", "跟进人", "截止日", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(rows, 3):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            if j in (1, 9):
                c.number_format = "yyyy-mm-dd"
    for j, w in enumerate([12, 7, 9, 9, 7, 40, 8, 9, 11, 22], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A3"
    xlsx = hk.new_path(out_dir / "班次记录.xlsx")
    wb.save(str(xlsx))

    print(f"已存：{xlsx}（{len(rows)} 行，{3} 天 × 2 个班次，白班、夜班各 3 个）")
    print("这份示例里埋了两条跨班次的未完成事项，用来看「承接自」标得对不对：")
    print("  · 2 号注塑机异响：白班报修 → 夜班、第二天白班一直没结 → 第三天白班换好配件才关掉")
    print("  · 配电房温度偏高：第二天夜班登记，第三天白班没写，自动承接过来")
    print("另外故意留了三处问题，用来试 check：")
    print("  · 第三天夜班接班人空着（漏填）")
    print("  · 「消防栓压力不足」是安全异常，没填跟进人（异常没有跟进人）")
    print("  · 「包材 B 到货」状态写已完成，备注却写「等质检确认」（状态和备注矛盾）")
    print("\n接着跑：check 班次记录.xlsx　→　handover 班次记录.xlsx")
    return 0


def cmd_doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        from openpyxl import Workbook
        Workbook()
        print(f"openpyxl {openpyxl.__version__}：能读班次记录表、能写待跟进清单和班组汇总")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    except Exception as e:  # noqa: BLE001
        ok = False
        print(f"openpyxl 能 import 但写不了文件：{e}")
    try:
        import docx
        from docx import Document
        Document()
        print(f"python-docx {getattr(docx, '__version__', '?')}：能写交接班记录 Word")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    except Exception as e:  # noqa: BLE001
        ok = False
        print(f"python-docx 能 import 但写不了文件：{e}")
    try:
        import importlib
        m = importlib.import_module("hk_route")
        mod = Path(getattr(m, "__file__", ""))
        print(f"公共库 hk_route 能 import：{mod.name}（{mod.parent.name}/）")
        for fn in ("UserError", "new_path", "need_file", "run"):
            if not hasattr(m, fn):
                ok = False
                print(f"公共库缺 {fn}，换一份新的 _common 再试")
    except ImportError as e:
        ok = False
        print(f"公共库 hk_route 没 import 到：{e}")
        print("在技能目录里跑时把 PYTHONPATH 指到 _common；打包后它就在 scripts 里。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="sh.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = cmd_doctor

    c = s.add_parser("check", help="查交接班记录：漏填、时间断档、缺班、重复登记、异常没跟进人、状态矛盾")
    c.add_argument("file", help="班次记录表（xlsx / csv）或交接记录 txt / md")
    c.add_argument("--sheet", help="Excel 里第几张表")

    c = s.add_parser("handover", help="出交接班记录 Word、待跟进清单和班组汇总 Excel")
    c.add_argument("file")
    c.add_argument("--sheet")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("sample", help="造一份 3 天 6 个班次的示例记录，故意留几处问题")
    c.add_argument("--out-dir", help="存到哪个目录（默认当前目录）")

    return hk.run(p, {"check": cmd_check, "handover": cmd_handover, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
