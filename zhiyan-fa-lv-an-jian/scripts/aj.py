"""案件时间轴与证据目录：读事实清单（日期、事件、涉及方、证据编号）和证据清单（证据编号、
名称、类型、页数、来源、证明目的、是否原件），按日期排时间轴、算相邻事件间隔、标关键节点，
按举证期限标出晚于期限的事实和证据；查证据编号重复、事实引用了不存在的证据、证据没被任何
事实引用、证据没写证明目的、类型不在六类、页数为负、日期认不出、日期倒挂。
出时间轴、证据目录、核对清单三份 Excel。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("时间轴和证据目录只按两张表里的内容排：日期、编号、类型按表里的原始写法认，认不出的单列出来；"
            "举证期限按 --evidence-deadline 给的日子判断，逾期证据能不能用、要不要说明理由由律师和法院定。")

EV_TYPES = ("书证", "物证", "电子数据", "证人证言", "鉴定意见", "勘验笔录")
TYPE_MAP = {
    "书证": ("书证", "书面证据", "书面材料", "书证材料", "文件证据"),
    "物证": ("物证", "实物证据"),
    "电子数据": ("电子数据", "电子证据", "电子记录", "电子数据证据", "数据电文"),
    "证人证言": ("证人证言", "证言", "证人证词", "证词"),
    "鉴定意见": ("鉴定意见", "鉴定结论", "鉴定报告", "鉴定书", "司法鉴定"),
    "勘验笔录": ("勘验笔录", "勘验记录", "勘验检查笔录", "现场勘验笔录", "勘验检查记录"),
}
NODE_WORDS = ("立案", "起诉", "开庭", "判决", "裁定", "调解", "上诉", "送达", "鉴定",
              "勘验", "举证", "质证", "执行", "撤诉", "和解", "仲裁", "保全")

# ---------- 表头 ----------

FACT_ALIASES = {
    "no": ("序号", "事实序号", "序", "行号", "条号", "编号"),
    "date": ("日期", "发生日期", "时间", "事实日期", "事件日期", "时间点", "发生时点"),
    "text": ("事件", "事实", "事件描述", "经过", "事实经过", "事项", "内容", "事实内容"),
    "party": ("涉及方", "当事人", "相对方", "涉及人员", "主体", "涉及主体", "各方", "相关方"),
    "ev": ("证据编号", "证据号", "关联证据", "对应证据", "证据清单编号", "引证", "证据"),
    "note": ("备注", "说明", "注明"),
}
FACT_ORDER = ["no", "date", "text", "party", "ev", "note"]
FACT_NAME = {"no": "序号", "date": "日期", "text": "事件", "party": "涉及方", "ev": "证据编号",
             "note": "备注"}

EV_ALIASES = {
    "no": ("证据编号", "证据号", "证据序号", "编号", "序号", "证据编码"),
    "name": ("名称", "证据名称", "证据", "材料名称", "文件名称", "文件名"),
    "type": ("类型", "证据类型", "种类", "证据种类", "类别", "证据类别"),
    "pages": ("页数", "页码", "张数", "页", "页数（页）", "共几页"),
    "source": ("来源", "证据来源", "出处", "取得方式", "提供人", "来源于"),
    "purpose": ("证明目的", "证明事项", "证明内容", "证明对象", "拟证明", "证明用途"),
    "orig": ("是否原件", "原件", "原件情况", "有无原件", "是否原件（是/否）", "原件与否"),
    "note": ("备注", "说明", "注明"),
}
EV_ORDER = ["no", "name", "type", "pages", "source", "purpose", "orig", "note"]
EV_NAME = {"no": "证据编号", "name": "名称", "type": "类型", "pages": "页数", "source": "来源",
           "purpose": "证明目的", "orig": "是否原件", "note": "备注"}

CAT_ORDER = ["证据编号", "引用", "证明目的", "类型", "页数", "举证期限", "日期", "参数"]

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
EXCEL_EPOCH = date(1899, 12, 30)
SPLIT_RE = re.compile(r"[、,，;；/／\s]+|和|及|与")
NONE_WORDS = ("", "无", "没有", "-", "—", "–", "/", "／", "n/a", "na", "暂无")


def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def norm_text(s):
    t = str(s or "").lower()
    t = re.sub(r"[\s　()（）\[\]【】,，。、；;：:·\-—_/／*×%％]+", "", t)
    return t


def norm_no(v):
    if v is None or isinstance(v, bool):
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    s = str(v).strip().replace("　", " ").strip()
    s = re.sub(r"\s+", "", s)
    s = s.translate(str.maketrans("０１２３４５６７８９（）【】", "0123456789()[]"))
    if s.endswith(".0") and s[:-2].isdigit():
        s = s[:-2]
    return s.upper()


def norm_type(v):
    t = norm_text(v)
    if not t:
        return ""
    for k, al in TYPE_MAP.items():
        if t in (norm_text(a) for a in al):
            return k
    best, kind = "", ""
    for k, al in TYPE_MAP.items():
        for a in al:
            na = norm_text(a)
            if na and na in t and len(na) > len(best):
                best, kind = na, k
    return kind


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


def find_header(rows, aliases, order, need):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, aliases, order)
        if not all(k in cols for k in need):
            continue
        sc = len(cols)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2]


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


def load_table(f, sheet, aliases, order, need, label, name_map):
    sheets = open_book(f, sheet)
    best = None
    for nm, rows in sheets:
        hrow, cols = find_header(rows, aliases, order, need)
        if hrow is None:
            continue
        if best is None or len(cols) > best[0]:
            best = (len(cols), nm, rows, hrow, cols)
    if best is None:
        raise hk.UserError(f"{f.name} 里没找到{label}：表头要有 " +
                           "、".join(name_map[r] for r in need) + "；表头放在前几行，别合并单元格")
    _, nm, rows, hrow, cols = best
    return nm, rows, hrow, cols


# ---------- 日期、数字 ----------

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


def parse_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, int):
        return Decimal(v)
    if isinstance(v, float):
        return Decimal(str(v))
    s = str(v).strip().replace(",", "").replace("，", "").replace(" ", "")
    if not s:
        return None
    neg = s.startswith("(") and s.endswith(")")
    m = re.search(r"[+-]?\d+(?:\.\d+)?", s)
    if not m:
        return None
    d = Decimal(m.group(0))
    return -d if neg and d > 0 else d


def parse_int(v):
    d = parse_num(v)
    if d is None:
        return None
    try:
        return int(d)
    except (ValueError, OverflowError):
        return None


def raw_text(v):
    if v is None:
        return ""
    if isinstance(v, datetime):
        return v.date().isoformat()
    if isinstance(v, date):
        return v.isoformat()
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def q(x):
    return (x if isinstance(x, Decimal) else Decimal(str(x))).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def fmt_d(d):
    return "" if d is None else d.isoformat()


def trunc(s, n):
    s = "" if s is None else str(s)
    out, w = "", 0
    for c in s:
        cw = 2 if unicodedata.east_asian_width(c) in "WF" else 1
        if w + cw > n:
            return out + "…"
        out += c
        w += cw
    return out


def split_nos(text):
    if text is None:
        return []
    s = str(text).strip()
    if norm_text(s) in NONE_WORDS:
        return []
    parts = [norm_no(p) for p in SPLIT_RE.split(s)]
    return [p for p in parts if p and norm_text(p) not in NONE_WORDS]


def natkey(s):
    return [int(t) if t.isdigit() else t for t in re.split(r"(\d+)", str(s))]


# ---------- 解析 ----------

def parse_facts(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        text = str(g("text") or "").strip()
        if not text:
            continue
        if text.startswith(("合计", "小计", "总计")):
            continue
        rec = {"row": i + 1, "seq": parse_int(g("no")), "text": text,
               "party": str(g("party") or "").strip(),
               "ev_text": raw_text(g("ev")),
               "note": str(g("note") or "").strip()}
        rec["evs"] = split_nos(g("ev"))
        rec["date"] = parse_date(g("date"))
        rec["raw_date"] = raw_text(g("date"))
        rec["label"] = (f"序号 {rec['seq']}" if rec["seq"] is not None else f"第 {rec['row']} 行")
        out.append(rec)
    return out


def parse_evs(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        no_raw = raw_text(g("no"))
        name = str(g("name") or "").strip()
        if not no_raw and not name:
            continue
        if name.startswith(("合计", "小计", "总计")):
            continue
        no = norm_no(g("no")) or f"（第{i + 1}行没写编号）"
        rec = {"row": i + 1, "no": no, "no_raw": no_raw, "name": name,
               "type": norm_type(g("type")), "type_raw": str(g("type") or "").strip(),
               "pages": parse_int(g("pages")),
               "source": str(g("source") or "").strip(),
               "purpose": str(g("purpose") or "").strip(),
               "orig": str(g("orig") or "").strip(),
               "note": str(g("note") or "").strip(),
               "cited": [], "late": False}
        out.append(rec)
    return out


# ---------- 计算 ----------

def orig_flag(v):
    t = norm_text(v)
    if not t:
        return ""
    if any(k in t for k in ("否", "复印", "影印", "抄件", "复制", "照片")):
        return "否"
    if any(k in t for k in ("是", "原件", "有", "√", "正本")):
        return "是"
    return t[:4]


def build_timeline(facts, filing, hearing, deadline, today):
    valid = sorted([f for f in facts if f["date"]], key=lambda x: (x["date"], x["row"]))
    invalid = [f for f in facts if not f["date"]]
    rows, prev = [], None
    for i, f in enumerate(valid, 1):
        tags = []
        if filing and f["date"] == filing:
            tags.append("立案")
        if hearing and f["date"] == hearing:
            tags.append("开庭")
        if deadline and f["date"] == deadline:
            tags.append("举证期限届满")
        if not tags and any(k in f["text"] for k in NODE_WORDS):
            tags.append("程序节点")
        f["late"] = bool(deadline and f["date"] > deadline)
        rows.append({"idx": i, "f": f, "gap": (f["date"] - prev).days if prev else None,
                     "ago": (today - f["date"]).days, "tags": "、".join(tags),
                     "late": f["late"], "bad_date": False})
        prev = f["date"]
    for j, f in enumerate(invalid, len(valid) + 1):
        f["late"] = False
        rows.append({"idx": j, "f": f, "gap": None, "ago": None, "tags": "",
                     "late": False, "bad_date": True})
    return rows


def analyze(facts, evs, filing=None, hearing=None, deadline=None, today=None):
    today = today or date.today()
    probs = []

    def P(lv, cat, where, who, what, fix):
        probs.append({"lv": lv, "cat": cat, "where": where, "who": who, "what": what, "fix": fix})

    index = {}
    for e in evs:
        index.setdefault(e["no"], []).append(e)

    for no, lst in index.items():
        if len(lst) > 1:
            P("✘", "证据编号", "、".join(f"第 {x['row']} 行" for x in lst), no,
              f"证据编号 {no} 重复登记 {len(lst)} 次：" +
              "；".join(f"第 {x['row']} 行「{trunc(x['name'], 14)}」" for x in lst),
              "同一份证据只登一行；复印件、不同部分的页另编编号（证 3-1、证 3-2）")

    for e in evs:
        if not e["type_raw"]:
            P("⚠", "类型", f"第 {e['row']} 行", e["no"], f"证据 {e['no']} 没写类型",
              "按六类填：书证、物证、电子数据、证人证言、鉴定意见、勘验笔录")
        elif not e["type"]:
            P("✘", "类型", f"第 {e['row']} 行", e["no"],
              f"类型「{trunc(e['type_raw'], 12)}」不在六类里",
              "改成书证 / 物证 / 电子数据 / 证人证言 / 鉴定意见 / 勘验笔录其中之一")

    for e in evs:
        if not e["purpose"]:
            P("⚠", "证明目的", f"第 {e['row']} 行", e["no"],
              f"证据 {e['no']}「{trunc(e['name'], 16)}」没写证明目的",
              "补一句这份证据要证明什么（合同成立、货物已交付、质量不合格……）")

    for e in evs:
        if e["pages"] is not None and e["pages"] < 0:
            P("✘", "页数", f"第 {e['row']} 行", e["no"],
              f"证据 {e['no']} 页数是 {e['pages']}，不能为负",
              "改成实际页数；页数按卷宗实际页数填，附件单页也算")
        elif e["pages"] is None:
            P("·", "页数", f"第 {e['row']} 行", e["no"], f"证据 {e['no']} 没写页数",
              "补上页数，装订卷宗、编页码都要用")

    for f in facts:
        for no in f["evs"]:
            if no not in index:
                P("✘", "引用", f"第 {f['row']} 行", no,
                  f"{f['label']} 引用了证据 {no}，证据清单里没有这个编号",
                  "补登这份证据，或把编号改对（证 1 / 1 / 证据 1 要统一写一种）")
            else:
                for e in index[no]:
                    e["cited"].append(f)

    for no in sorted(index, key=natkey):
        if not index[no][0]["cited"]:
            e = index[no][0]
            P("⚠", "引用", f"第 {e['row']} 行", no,
              f"证据 {no}「{trunc(e['name'], 16)}」没有被任何事实引用",
              "看是不是漏了关联事实；确实用不上的，从清单里删掉，别当凑数的证据交上去")

    first = {}
    for f in sorted([x for x in facts if x["date"]], key=lambda x: (x["date"], x["row"])):
        for no in f["evs"]:
            if no in index and no not in first:
                first[no] = f
    late_set = set()
    if deadline:
        for f in facts:
            if f["date"] and f["date"] > deadline:
                P("⚠", "举证期限", f"第 {f['row']} 行", "",
                  f"{f['label']} 日期 {fmt_d(f['date'])} 晚于举证期限 {fmt_d(deadline)}，"
                  f"超 {(f['date'] - deadline).days} 天",
                  "核实相关证据是否在期限内提交；逾期提供证据可能不被采纳，需要说明理由")
        for no, f in first.items():
            if f["date"] > deadline:
                late_set.add(no)
                P("⚠", "举证期限", f"第 {f['row']} 行", no,
                  f"证据 {no} 最早由{f['label']}（{fmt_d(f['date'])}）引用，晚于举证期限 "
                  f"{fmt_d(deadline)} → 已过举证期限",
                  "确认这份证据的提交时间；逾期的准备书面说明或申请，别默认能直接用")
        for e in evs:
            e["late"] = e["no"] in late_set

    for f in facts:
        if f["date"] is None:
            what = (f"日期「{trunc(f['raw_date'], 12)}」认不出" if f["raw_date"]
                    else "没填日期")
            P("⚠", "日期", f"第 {f['row']} 行", f["label"], f"{f['label']} {what}",
              "写成 2026-04-10、2026/4/10、2026年4月10日、20260410 都认；只写到月、写上旬的认不出")

    ordered = sorted(facts, key=lambda x: (x["seq"] if x["seq"] is not None else 10 ** 9 + x["row"],
                                           x["row"]))
    prev = None
    for f in ordered:
        if not f["date"]:
            continue
        if prev is not None and f["date"] < prev["date"]:
            P("⚠", "日期", f"第 {prev['row']} 行 → 第 {f['row']} 行", "",
              f"日期倒挂：{prev['label']} 是 {fmt_d(prev['date'])}，"
              f"后面的 {f['label']} 却是 {fmt_d(f['date'])}",
              "按时间先后调顺序；如果日期没填错，说明序号是后加的，改序号即可")
        prev = f

    if filing and hearing and hearing < filing:
        P("⚠", "参数", "参数", "--filing / --hearing",
          f"开庭日 {fmt_d(hearing)} 早于立案日 {fmt_d(filing)}", "核对两个日期是不是填反了")
    if filing and deadline and deadline < filing:
        P("⚠", "参数", "参数", "--filing / --evidence-deadline",
          f"举证期限 {fmt_d(deadline)} 早于立案日 {fmt_d(filing)}", "核对举证期限是不是填错了")
    if hearing and deadline and hearing < deadline:
        P("⚠", "参数", "参数", "--hearing / --evidence-deadline",
          f"开庭日 {fmt_d(hearing)} 早于举证期限 {fmt_d(deadline)}", "核对两个日期是不是填反了")

    probs.sort(key=lambda p: (CAT_ORDER.index(p["cat"]) if p["cat"] in CAT_ORDER else 99,
                              p["lv"] != "✘", p["where"]))

    tl = build_timeline(facts, filing, hearing, deadline, today)
    valid = [r for r in tl if not r["bad_date"]]
    span = (valid[-1]["f"]["date"] - valid[0]["f"]["date"]).days if len(valid) > 1 else 0
    by_type = {}
    for e in evs:
        k = e["type"] or "认不出"
        by_type[k] = by_type.get(k, 0) + 1
    bad = sum(1 for p in probs if p["lv"] == "✘")
    warn = sum(1 for p in probs if p["lv"] == "⚠")
    if bad:
        verdict = f"有 {bad} 个必须改的问题，改完再提交材料"
    elif warn:
        verdict = f"没有硬伤，{warn} 处要留意"
    else:
        verdict = "编号、引用、类型、页码、期限都对得上"
    return {"facts": facts, "evs": evs, "tl": tl, "probs": probs, "bad": bad, "warn": warn,
            "info": sum(1 for p in probs if p["lv"] == "·"), "by_type": by_type,
            "late_set": late_set, "first": first,
            "first_date": valid[0]["f"]["date"] if valid else None,
            "last_date": valid[-1]["f"]["date"] if valid else None, "span": span,
            "pages": sum(e["pages"] for e in evs if e["pages"] and e["pages"] > 0),
            "n_orig": sum(1 for e in evs if orig_flag(e["orig"]) == "是"),
            "verdict": verdict,
            "nodes": node_rows(filing, hearing, deadline, facts, today)}


def node_rows(filing, hearing, deadline, facts, today):
    nodes = []
    if filing:
        nodes.append(("立案", filing, "--filing", "立案日"))
    if deadline:
        nodes.append(("举证期限届满", deadline, "--evidence-deadline",
                      "晚于此日引用、提交的证据标 ⚠ 已过举证期限"))
    if hearing:
        nodes.append(("开庭", hearing, "--hearing", "开庭日"))
    nodes.sort(key=lambda x: x[1])
    out, prev = [], None
    for name, d, src, note in nodes:
        rows_ = [f["row"] for f in facts if f["date"] == d]
        out.append({"name": name, "date": d, "ago": (today - d).days,
                    "gap": (d - prev).days if prev else None, "src": src,
                    "where": "、".join(f"第 {r} 行" for r in rows_) or "（表里没有对应事实）",
                    "note": note})
        prev = d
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
        print("  ".join(pad(v, widths[i], right=(i > 0 and bool(re.fullmatch(r"-?[\d,.]+", str(v)))))
                       for i, v in enumerate(r)))


def print_summary(res, meta):
    print(f"材料：事实 {len(res['facts'])} 条，证据 {len(res['evs'])} 行"
          f"（{len({e['no'] for e in res['evs']})} 个编号），共 {res['pages']} 页")
    print("\n一、时间轴")
    if res["first_date"]:
        print(f"  {fmt_d(res['first_date'])} → {fmt_d(res['last_date'])}，跨度 {res['span']} 天，"
              f"{len([r for r in res['tl'] if not r['bad_date']])} 条有日期的按时间排好")
    if res["nodes"]:
        for n in res["nodes"]:
            gap = f"距上一节点 {n['gap']} 天" if n["gap"] is not None else ""
            print(f"  · {n['name']} {fmt_d(n['date'])}（距今 {n['ago']} 天）{gap}")
    long_gap = max((r for r in res["tl"] if r["gap"] is not None), key=lambda r: r["gap"],
                   default=None)
    if long_gap and long_gap["gap"]:
        print(f"  最长间隔 {long_gap['gap']} 天：{fmt_d(long_gap['f']['date'] - timedelta(days=long_gap['gap']))}"
              f" → {fmt_d(long_gap['f']['date'])}（{trunc(long_gap['f']['text'], 20)}）")

    print("\n二、证据")
    if res["by_type"]:
        rows = [[k, v] for k, v in sorted(res["by_type"].items(), key=lambda kv: -kv[1])]
        print_table(["类型", "件数"], rows)
    print(f"  原件 {res['n_orig']} 份；被事实引用 {len(res['first'])} 个编号，"
          f"{len({e['no'] for e in res['evs']}) - len(res['first'])} 个没被引用")
    if meta.get("deadline"):
        print(f"  举证期限 {meta['deadline']}：晚于期限的证据 {len(res['late_set'])} 份"
              + (f"（{'、'.join(sorted(res['late_set'], key=natkey))}）" if res["late_set"] else ""))

    print(f"\n三、数据检查：✘ {res['bad']} 条，⚠ {res['warn']} 条，· {res['info']} 条")
    shown = [p for p in res["probs"] if p["lv"] in ("✘", "⚠")][:8]
    for p in shown:
        print(f"  {p['lv']} {p['cat']}　{p['where']}　{trunc(p['what'], 46)}")
    rest = len([p for p in res["probs"] if p["lv"] in ("✘", "⚠")]) - len(shown)
    if rest > 0:
        print(f"  （还有 {rest} 条，见「核对清单」）")
    if not [p for p in res["probs"] if p["lv"] in ("✘", "⚠")]:
        print("  没发现问题。")
    print(f"\n结论：{res['verdict']}")


# ---------- Excel ----------

def _head(ws, row, head, fill, border, center, bold=True):
    from openpyxl.styles import Font
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = Font(bold=bold)
        c.fill = fill
        c.alignment = center
        c.border = border


def _widths(ws, widths):
    from openpyxl.utils import get_column_letter
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w


def _style():
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    thin = Side(style="thin", color="B0B0B0")
    return {
        "head": PatternFill("solid", fgColor="DCE6F1"),
        "red": PatternFill("solid", fgColor="FFC7CE"),
        "yellow": PatternFill("solid", fgColor="FFEB9C"),
        "green": PatternFill("solid", fgColor="E2EFDA"),
        "box": Border(left=thin, right=thin, top=thin, bottom=thin),
        "center": Alignment(horizontal="center", vertical="center"),
        "wrap": Alignment(vertical="top", wrap_text=True),
        "bold": Font(bold=True),
        "title": Font(bold=True, size=12),
        "big": Font(bold=True, size=14),
    }


def build_timeline_xlsx(out, res, meta):
    from openpyxl import Workbook

    st = _style()
    wb = Workbook()
    ws = wb.active
    ws.title = "案件概况"
    ws["A1"] = "案件时间轴（示例数字按表里的日期算）"
    ws["A1"].font = st["big"]
    ws.merge_cells("A1:C1")
    _head(ws, 3, ["项目", "内容", "说明"], st["head"], st["box"], st["center"])
    rows = [
        ("数据来源", f"{meta['fact_file']}（{meta['fact_sheet']}）、"
                     f"{meta['ev_file']}（{meta['ev_sheet']}）", ""),
        ("今天", fmt_d(meta["today"]), "距今天数、举证期限是否已过都按这天算"),
        ("立案日", fmt_d(meta["filing"]) or "（没给）", "--filing"),
        ("开庭日", fmt_d(meta["hearing"]) or "（没给）", "--hearing"),
        ("举证期限", fmt_d(meta["deadline"]) or "（没给）", "--evidence-deadline"),
        ("事实条数", len(res["facts"]), f"有日期 {len([r for r in res['tl'] if not r['bad_date']])} 条，"
                                       f"认不出日期 {len([r for r in res['tl'] if r['bad_date']])} 条"),
        ("时间跨度", f"{fmt_d(res['first_date']) or '—'} → {fmt_d(res['last_date']) or '—'}，{res['span']} 天", ""),
        ("证据", f"{len(res['evs'])} 行 / {len({e['no'] for e in res['evs']})} 个编号，共 {res['pages']} 页",
         f"原件 {res['n_orig']} 份（是否原件写「是」的）"),
        ("被引用", f"{len({e['no'] for e in res['evs']})} 个编号里 {len(res['first'])} 个有事实引用",
         "没被引用的证据在核对清单里逐条列出"),
        ("问题", f"✘ {res['bad']} 条、⚠ {res['warn']} 条", "详见核对清单.xlsx"),
        ("结论", res["verdict"], ""),
    ]
    for i, (k, v, note) in enumerate(rows, 4):
        ws.cell(i, 1, k).font = st["bold"]
        ws.cell(i, 2, v)
        ws.cell(i, 3, note)
        for j in range(1, 4):
            ws.cell(i, j).border = st["box"]
            ws.cell(i, j).alignment = st["wrap"]
    _widths(ws, [14, 56, 40])

    ws2 = wb.create_sheet("时间轴")
    head = ["序号", "日期", "距今（天）", "间隔（天）", "事件", "涉及方", "证据编号",
            "证据数", "关键节点", "备注"]
    ws2.append([f"时间轴：{fmt_d(res['first_date']) or '—'} 至 {fmt_d(res['last_date']) or '—'}，"
                f"共 {len(res['facts'])} 条（按日期排）"])
    ws2["A1"].font = st["title"]
    _head(ws2, 3, head, st["head"], st["box"], st["center"])
    r0 = 4
    for i, r in enumerate(res["tl"]):
        f = r["f"]
        note = f["note"]
        if r["bad_date"]:
            note = (f"日期认不出：原值「{trunc(f['raw_date'], 12)}」" + ("；" + note if note else ""))
        elif r["late"]:
            note = ("晚于举证期限" + ("；" + note if note else ""))
        ws2.append([r["idx"], fmt_d(f["date"]) or trunc(f["raw_date"], 12) or "（空）",
                    r["ago"] if r["ago"] is not None else "", r["gap"] if r["gap"] is not None else "",
                    f["text"], f["party"], f["ev_text"],
                    len(f["evs"]) if f["evs"] else 0, r["tags"], note])
        row = r0 + i
        for j in range(1, len(head) + 1):
            c = ws2.cell(row, j)
            c.border = st["box"]
            c.alignment = st["wrap"]
            if r["bad_date"]:
                c.fill = st["yellow"]
            elif r["late"]:
                c.fill = st["red"]
        if r["tags"]:
            ws2.cell(row, 9).font = st["bold"]
    _widths(ws2, [6, 12, 9, 9, 34, 16, 18, 7, 14, 26])
    ws2.freeze_panes = "C4"

    ws3 = wb.create_sheet("关键节点")
    head3 = ["节点", "日期", "距今（天）", "间隔（天）", "对应事实", "说明"]
    _head(ws3, 1, head3, st["head"], st["box"], st["center"])
    for i, n in enumerate(res["nodes"], 2):
        ws3.append([n["name"], fmt_d(n["date"]), n["ago"],
                    n["gap"] if n["gap"] is not None else "", n["where"], n["note"]])
        for j in range(1, len(head3) + 1):
            ws3.cell(i, j).border = st["box"]
        ws3.cell(i, 1).font = st["bold"]
    if not res["nodes"]:
        ws3.cell(2, 1, "没给 --filing / --hearing / --evidence-deadline，没有法定期限节点可排")
        ws3.merge_cells("A2:F2")
    else:
        last = len(res["nodes"]) + 3
        ws3.cell(last, 1, "提示").font = st["bold"]
        ws3.cell(last, 2, "间隔按日期先后算；日期认不出的事实排在时间轴最后，不参与间隔计算")
        ws3.merge_cells(start_row=last, start_column=2, end_row=last, end_column=6)
    _widths(ws3, [16, 12, 10, 10, 24, 44])

    wb.save(str(out))
    return len(res["facts"])


def build_dir_xlsx(out, res, meta):
    from openpyxl import Workbook

    st = _style()
    wb = Workbook()
    ws = wb.active
    ws.title = "证据目录"
    head = ["序号", "证据编号", "名称", "类型", "页数", "来源", "证明目的", "是否原件",
            "引用次数", "首次引用", "关联事实", "举证期限", "备注"]
    ws.append([f"证据目录：{len(res['evs'])} 行 / {len({e['no'] for e in res['evs']})} 个编号，"
               f"共 {res['pages']} 页" + (f"；举证期限 {fmt_d(meta['deadline'])}" if meta["deadline"] else "")])
    ws["A1"].font = st["title"]
    _head(ws, 3, head, st["head"], st["box"], st["center"])
    evs = sorted(res["evs"], key=lambda e: natkey(e["no"]))
    counts = {}
    for e in res["evs"]:
        counts[e["no"]] = counts.get(e["no"], 0) + 1
    r0 = 4
    for i, e in enumerate(evs, 1):
        notes = []
        if counts[e["no"]] > 1:
            notes.append("重复登记")
        if e["no"].startswith("（第") and "没写编号" in e["no"]:
            notes.append("没写编号")
        if e["pages"] is not None and e["pages"] < 0:
            notes.append("页数为负")
        if not e["cited"]:
            notes.append("没有被事实引用")
        if not e["purpose"]:
            notes.append("没写证明目的")
        if not e["type"]:
            notes.append("类型认不出" if e["type_raw"] else "没写类型")
        if e["note"]:
            notes.append(e["note"])
        notes = list(dict.fromkeys(notes))
        first = res["first"].get(e["no"])
        ws.append([i, e["no_raw"] or "（空）", e["name"], e["type"] or "认不出",
                   e["pages"] if e["pages"] is not None else "",
                   e["source"], e["purpose"], orig_flag(e["orig"]) or e["orig"],
                   len(e["cited"]), fmt_d(first["date"]) if first else "",
                   "、".join(f"第 {f['row']} 行" for f in e["cited"]),
                   "⚠ 已过" if e["late"] else "",
                   "；".join(notes)])
        row = r0 + i - 1
        for j in range(1, len(head) + 1):
            c = ws.cell(row, j)
            c.border = st["box"]
            c.alignment = st["wrap"]
            if "重复登记" in notes or "页数为负" in notes:
                c.fill = st["red"]
            elif e["late"]:
                c.fill = st["yellow"]
    if not evs:
        ws.cell(r0, 1, "证据清单里没有数据行")
    _widths(ws, [6, 12, 22, 10, 7, 16, 34, 9, 8, 12, 18, 10, 26])
    ws.freeze_panes = "C4"

    ws2 = wb.create_sheet("按类型统计")
    head2 = ["类型", "件数", "页数", "原件数", "件数占比"]
    _head(ws2, 1, head2, st["head"], st["box"], st["center"])
    total = len(res["evs"]) or 1
    order = [t for t in EV_TYPES if t in res["by_type"]] + \
            [t for t in res["by_type"] if t not in EV_TYPES]
    r = 2
    for t in order:
        lst = [e for e in res["evs"] if (e["type"] or "认不出") == t]
        ws2.append([t, len(lst), sum(e["pages"] for e in lst if e["pages"] and e["pages"] > 0),
                    sum(1 for e in lst if orig_flag(e["orig"]) == "是"),
                    round(len(lst) / total, 4)])
        ws2.cell(r, 5).number_format = "0.00%"
        for j in range(1, 6):
            ws2.cell(r, j).border = st["box"]
        r += 1
    ws2.append(["合计", len(res["evs"]), res["pages"], res["n_orig"], 1 if res["evs"] else 0])
    ws2.cell(r, 5).number_format = "0.00%"
    for j in range(1, 6):
        ws2.cell(r, j).border = st["box"]
        ws2.cell(r, j).font = st["bold"]
        ws2.cell(r, j).fill = st["green"]
    tip = r + 2
    ws2.cell(tip, 1, "件数按行算：同一编号登记两行的，两行都计；类型认不出的单列一行，先改类型再看占比。")
    ws2.merge_cells(start_row=tip, start_column=1, end_row=tip, end_column=5)
    _widths(ws2, [14, 9, 9, 9, 11])

    ws3 = wb.create_sheet("提交清单")
    ws3["A1"] = "证据清单（提交用，可直接打印）"
    ws3["A1"].font = st["big"]
    ws3.merge_cells("A1:E1")
    ws3["A1"].alignment = st["center"]
    head3 = ["序号", "证据编号", "证据名称", "页数", "证明目的"]
    _head(ws3, 3, head3, st["head"], st["box"], st["center"])
    r = 4
    for i, e in enumerate(evs, 1):
        ws3.append([i, e["no_raw"] or "（空）", e["name"], e["pages"] if e["pages"] is not None else "",
                    e["purpose"]])
        for j in range(1, 6):
            ws3.cell(r, j).border = st["box"]
            ws3.cell(r, j).alignment = st["wrap"]
        r += 1
    r += 1
    ws3.cell(r, 1, "提交人：____________　　提交日期：____________　　接收人：____________")
    ws3.cell(r, 1).font = st["bold"]
    ws3.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5)
    ws3.cell(r + 1, 1, "说明：页数合计 " + str(res["pages"]) + " 页；原件 "
             + str(res["n_orig"]) + " 份。份数、页码按法院要求装订。")
    ws3.merge_cells(start_row=r + 1, start_column=1, end_row=r + 1, end_column=5)
    _widths(ws3, [6, 12, 30, 8, 48])

    wb.save(str(out))
    return len(evs)


def build_check_xlsx(out, res, meta):
    from openpyxl import Workbook

    st = _style()
    wb = Workbook()
    ws = wb.active
    ws.title = "核对清单"
    head = ["级别", "类别", "位置", "对象", "问题", "怎么改"]
    ws.append([f"核对清单：✘ {res['bad']} 条、⚠ {res['warn']} 条、· {res['info']} 条　{res['verdict']}"])
    ws["A1"].font = st["title"]
    _head(ws, 3, head, st["head"], st["box"], st["center"])
    r = 4
    for p in res["probs"]:
        ws.append([p["lv"], p["cat"], p["where"], p["who"], p["what"], p["fix"]])
        fill = st["red"] if p["lv"] == "✘" else (st["yellow"] if p["lv"] == "⚠" else None)
        for j in range(1, len(head) + 1):
            c = ws.cell(r, j)
            c.border = st["box"]
            c.alignment = st["wrap"]
            if fill:
                c.fill = fill
        r += 1
    if not res["probs"]:
        ws.cell(4, 1, "没发现问题：编号不重复、引用都对得上、类型都在六类里、页数正常、期限没超。")
        ws.merge_cells(start_row=4, start_column=1, end_row=4, end_column=6)
    _widths(ws, [6, 10, 22, 16, 52, 46])
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("统计")
    head2 = ["类别", "✘", "⚠", "·", "合计", "结论"]
    _head(ws2, 1, head2, st["head"], st["box"], st["center"])
    r = 2
    for cat in CAT_ORDER:
        lst = [p for p in res["probs"] if p["cat"] == cat]
        if not lst:
            continue
        b = sum(1 for p in lst if p["lv"] == "✘")
        w = sum(1 for p in lst if p["lv"] == "⚠")
        i = sum(1 for p in lst if p["lv"] == "·")
        ws2.append([cat, b, w, i, len(lst), "有必须改的" if b else ("要留意" if w else "没问题")])
        for j in range(1, 7):
            ws2.cell(r, j).border = st["box"]
        r += 1
    ws2.append(["合计", res["bad"], res["warn"], res["info"],
                len(res["probs"]), res["verdict"]])
    for j in range(1, 7):
        ws2.cell(r, j).border = st["box"]
        ws2.cell(r, j).font = st["bold"]
        ws2.cell(r, j).fill = st["green"]
    _widths(ws2, [12, 6, 6, 6, 8, 40])

    ws3 = wb.create_sheet("口径说明")
    ws3["A1"] = "每一项是怎么判的"
    ws3["A1"].font = st["title"]
    ws3.merge_cells("A1:C1")
    _head(ws3, 3, ["类别", "级别", "判定口径"], st["head"], st["box"], st["center"])
    rules = [
        ("证据编号", "✘", "同一编号在证据清单里出现两行及以上；编号先去掉空格、全角转半角再比，证 1 和 证1 算同一个"),
        ("引用", "✘", "事实的「证据编号」列里写了，但证据清单里没有这个编号（顿号、逗号、分号、空格分隔都认）"),
        ("引用", "⚠", "证据清单里的编号没有被任何一条事实引用"),
        ("证明目的", "⚠", "证据的「证明目的」列是空的"),
        ("类型", "✘", "类型不在书证、物证、电子数据、证人证言、鉴定意见、勘验笔录六类里（近义写法会自动归到六类）"),
        ("类型", "⚠", "类型列是空的"),
        ("页数", "✘", "页数是负数"),
        ("页数", "·", "页数没填，不计入总页数"),
        ("举证期限", "⚠", "事实日期晚于 --evidence-deadline；或证据最早被引用的事实日期晚于期限（按最早引用日判断是否逾期）"),
        ("日期", "⚠", "日期认不出（只写到月、写上旬、写成「4 月初」的认不出）；或者序号顺序和日期先后倒挂"),
        ("参数", "⚠", "开庭日早于立案日、举证期限早于立案日、开庭日早于举证期限"),
    ]
    r = 4
    for cat, lv, rule in rules:
        ws3.append([cat, lv, rule])
        for j in range(1, 4):
            ws3.cell(r, j).border = st["box"]
            ws3.cell(r, j).alignment = st["wrap"]
        r += 1
    ws3.cell(r + 1, 1, DISCLAIM)
    ws3.merge_cells(start_row=r + 1, start_column=1, end_row=r + 1, end_column=3)
    ws3.cell(r + 1, 1).alignment = st["wrap"]
    _widths(ws3, [12, 6, 96])

    wb.save(str(out))
    return len(res["probs"])


# ---------- 命令 ----------

def load_facts_file(f, sheet):
    nm, rows, hrow, cols = load_table(f, sheet, FACT_ALIASES, FACT_ORDER, ("date", "text"),
                                      "事实清单", FACT_NAME)
    return nm, parse_facts(rows, hrow, cols), cols


def load_evs_file(f, sheet):
    nm, rows, hrow, cols = load_table(f, sheet, EV_ALIASES, EV_ORDER, ("no",),
                                      "证据清单", EV_NAME)
    return nm, parse_evs(rows, hrow, cols), cols


def cmd_build(a):
    ff = hk.need_file(a.facts, ".xlsx", ".xlsm", ".csv")
    ef = hk.need_file(a.evidence, ".xlsx", ".xlsm", ".csv")
    today = parse_date(a.today) or date.today()
    filing = parse_date(a.filing)
    hearing = parse_date(a.hearing)
    deadline = parse_date(a.evidence_deadline)
    for raw, val, name in ((a.filing, filing, "--filing"), (a.hearing, hearing, "--hearing"),
                           (a.evidence_deadline, deadline, "--evidence-deadline")):
        if raw and val is None:
            raise hk.UserError(f"{name} 的日期「{raw}」认不出：写成 2026-04-10 这种")

    fnm, facts, fcols = load_facts_file(ff, a.fact_sheet)
    enm, evs, ecols = load_evs_file(ef, a.ev_sheet)
    if not facts:
        raise hk.UserError(f"「{fnm}」里只有表头，没有事实；先跑 sample 看看表该怎么填")
    if not evs:
        raise hk.UserError(f"「{enm}」里只有表头，没有证据；先跑 sample 看看表该怎么填")

    res = analyze(facts, evs, filing, hearing, deadline, today)

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    x1 = hk.new_path(out_dir / "时间轴.xlsx")
    x2 = hk.new_path(out_dir / "证据目录.xlsx")
    x3 = hk.new_path(out_dir / "核对清单.xlsx")
    meta = {"today": today, "filing": filing, "hearing": hearing, "deadline": deadline,
            "fact_file": ff.name, "fact_sheet": fnm, "ev_file": ef.name, "ev_sheet": enm}
    build_timeline_xlsx(x1, res, meta)
    build_dir_xlsx(x2, res, meta)
    build_check_xlsx(x3, res, meta)

    print(f"读表：{ff.name}（工作表「{fnm}」）事实 {len(facts)} 条；"
          f"{ef.name}（工作表「{enm}」）证据 {len(evs)} 行")
    print("事实清单认出 " + str(len(fcols)) + " 列：" +
          "、".join(FACT_NAME[r] for r in FACT_ORDER if r in fcols))
    print("证据清单认出 " + str(len(ecols)) + " 列：" +
          "、".join(EV_NAME[r] for r in EV_ORDER if r in ecols))
    print_summary(res, meta)
    print("\n已生成：")
    print(f"  {x1}")
    print("    案件概况、时间轴（日期、距今、间隔、关键节点）、关键节点")
    print(f"  {x2}")
    print("    证据目录（引用次数、关联事实、举证期限）、按类型统计、提交清单")
    print(f"  {x3}")
    print("    核对清单（级别、类别、位置、问题、怎么改）、统计、口径说明")
    print("\n改过表之后重新跑，同名文件不覆盖，会自动加 _2。")
    return 0


def classify(f, sheet=None):
    best = (0, None)
    for nm, rows in open_book(f, sheet):
        hf, cf = find_header(rows, FACT_ALIASES, FACT_ORDER, ("date", "text"))
        he, ce = find_header(rows, EV_ALIASES, EV_ORDER, ("no",))
        sc = {"fact": len(cf) + (2 if hf is not None and "text" in cf else 0),
              "ev": len(ce) + (2 if he is not None and "type" in ce else 0)}
        if hf is None:
            sc["fact"] = 0
        if he is None:
            sc["ev"] = 0
        kind = max(sc, key=lambda k: (sc[k], k == "ev"))
        if sc[kind] > best[0]:
            best = (sc[kind], kind)
    return best[1]


def sibling(f, names):
    for n in names:
        p = f.parent / n
        if p.is_file():
            return p
    return None


def cmd_check(a):
    if not a.files:
        return inner_check()
    return file_check(a)


def file_check(a):
    files = [hk.need_file(p, ".xlsx", ".xlsm", ".csv") for p in a.files]
    if len(files) > 2:
        raise hk.UserError("check 最多看两个文件：事实清单 + 证据清单")
    today = parse_date(a.today) or date.today()
    filing = parse_date(a.filing)
    hearing = parse_date(a.hearing)
    deadline = parse_date(a.evidence_deadline)
    facts, evs, names = None, None, {}
    for f in files:
        kind = classify(f)
        if kind == "fact":
            nm, facts, _ = load_facts_file(f, a.fact_sheet)
            names["fact"] = f"{f.name}（工作表「{nm}」）"
        elif kind == "ev":
            nm, evs, _ = load_evs_file(f, a.ev_sheet)
            names["ev"] = f"{f.name}（工作表「{nm}」）"
        else:
            raise hk.UserError(f"{f.name} 看不出是什么：事实清单要有「日期」「事件」，"
                               "证据清单要有「证据编号」")
    if facts is not None and evs is None:
        sib = sibling(files[0], ("证据清单.xlsx", "证据清单表.xlsx", "证据目录.xlsx"))
        if sib is not None:
            nm, evs, _ = load_evs_file(sib, None)
            names["ev"] = f"{sib.name}（工作表「{nm}」，同目录顺带读的）"
    if evs is not None and facts is None:
        sib = sibling(files[0], ("事实清单.xlsx", "事实清单表.xlsx", "案件事实.xlsx"))
        if sib is not None:
            nm, facts, _ = load_facts_file(sib, None)
            names["fact"] = f"{sib.name}（工作表「{nm}」，同目录顺带读的）"

    print("体检：")
    for k, label in (("fact", "事实清单"), ("ev", "证据清单")):
        if k in names:
            print(f"  {names[k]}")
        else:
            print(f"  （没给{label}，相关检查跳过）")

    res = analyze(facts or [], evs or [], filing, hearing, deadline, today)
    shown = [p for p in res["probs"] if p["lv"] in ("✘", "⚠")]
    print(f"\n发现 {len(shown)} 个问题：")
    for p in shown:
        print(f"  {p['lv']} {p['cat']}　{p['where']}　{p['what']}")
        print(f"     改法：{p['fix']}")
    if not shown:
        print("  没发现问题：编号不重复、引用都对得上、证据都有证明目的、类型都在六类里、页数正常。")
    print(f"\n体检完毕：{len(shown)} 个问题（✘ {res['bad']} 必须改、⚠ {res['warn']} 留意）。")
    if facts is None or evs is None:
        print("想连引用关系、举证期限一起看，把两个文件都传上："
              "check 事实清单.xlsx 证据清单.xlsx")
    if not deadline:
        print("要查逾期证据，加 --evidence-deadline 2026-05-20。")
    return 0


def inner_check():
    print("内置例子自检（案件时间轴与证据目录）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    def F(row, seq, d, text, ev=""):
        return {"row": row, "seq": seq, "date": date.fromisoformat(d) if d else None,
                "raw_date": d or "4月上旬", "text": text, "party": "甲、乙",
                "ev_text": ev, "evs": split_nos(ev), "note": "",
                "label": f"序号 {seq}" if seq is not None else f"第 {row} 行"}

    def E(row, no, name, typ, pages, purpose="证明事实", orig="是"):
        return {"row": row, "no": norm_no(no), "no_raw": no, "name": name,
                "type": norm_type(typ), "type_raw": typ, "pages": pages, "source": "甲方",
                "purpose": purpose, "orig": orig, "note": "", "cited": [], "late": False}

    facts = [F(2, 1, "2026-03-02", "法院立案受理"),
             F(3, 2, "2026-03-15", "签订购销合同", "证1、证2"),
             F(4, 3, "2026-04-20", "乙方提出质量异议", "证4"),
             F(5, 4, "2026-04-02", "交付货物", "证3、证8"),
             F(6, 5, "2026-05-10", "发出催款函并申请财产保全", "证5"),
             F(7, 6, "2026-05-25", "乙方回函拒付", "证6、证7"),
             F(8, 7, "2026-06-18", "开庭审理", "证1、证3、证9"),
             F(9, 8, None, "电话沟通质量问题", "证7")]
    evs = [E(2, "证1", "购销合同", "书证", 12),
           E(3, "证1", "购销合同（重复登记）", "书证", 12),
           E(4, "证2", "订单确认单", "书证", 3),
           E(5, "证3", "送货单", "书证", 5),
           E(6, "证4", "质量检验报告", "鉴定意见", 8),
           E(7, "证5", "催款函", "书证", 4, purpose=""),
           E(8, "证6", "乙方回函", "书证", 2),
           E(9, "证7", "微信记录", "财务凭证", 15),
           E(10, "证8", "现场照片", "勘验笔录", -2),
           E(11, "证9", "补充协议", "书证", 6),
           E(12, "证20", "往来邮件", "电子数据", 9)]

    print("\n例子 1：时间轴排序、间隔、跨度、关键节点")
    res = analyze(facts, evs, filing=date(2026, 3, 2), hearing=date(2026, 6, 18),
                  deadline=date(2026, 5, 20), today=date(2026, 12, 7))
    tl = [r for r in res["tl"] if not r["bad_date"]]
    ok([r["f"]["text"] for r in tl][:3] == ["法院立案受理", "签订购销合同", "交付货物"],
       "按日期排：立案 → 签约 → 交付（04-02 排在 04-20 前面）")
    ok(tl[1]["gap"] == 13, f"03-02 → 03-15 间隔 13 天（实际 {tl[1]['gap']}）")
    ok(tl[2]["gap"] == 18, f"03-15 → 04-02 间隔 18 天（实际 {tl[2]['gap']}）")
    ok(tl[3]["gap"] == 18, f"04-02 → 04-20 间隔 18 天（实际 {tl[3]['gap']}）")
    ok(tl[4]["gap"] == 20, f"04-20 → 05-10 间隔 20 天（实际 {tl[4]['gap']}）")
    ok(tl[5]["gap"] == 15, f"05-10 → 05-25 间隔 15 天（实际 {tl[5]['gap']}）")
    ok(tl[6]["gap"] == 24, f"05-25 → 06-18 间隔 24 天（实际 {tl[6]['gap']}）")
    ok(res["span"] == 108, f"03-02 到 06-18 跨度 108 天（实际 {res['span']}）")
    ok(tl[0]["tags"] == "立案", "03-02 按 --filing 标「立案」")
    ok(tl[4]["tags"] == "程序节点", "「申请财产保全」按关键词标「程序节点」")
    ok(tl[6]["tags"] == "开庭", "06-18 按 --hearing 标「开庭」")
    ok(res["tl"][-1]["bad_date"], "认不出日期的一条排在时间轴最后")

    print("\n例子 2：证据编号重复、未被引用")
    ok(any("证1 重复登记 2 次" in p["what"] for p in res["probs"]), "查得出证1 重复登记")
    ok(any(p["cat"] == "引用" and p["who"] == "证20" and "没有被任何事实引用" in p["what"]
           for p in res["probs"]), "证20 没被任何事实引用 → 报 ⚠")
    ok(not any("引用了证据 证9" in p["what"] for p in res["probs"]),
       "证9 在清单里，不报引用不存在")

    print("\n例子 3：清单里没有的编号")
    facts3 = facts + [F(10, 9, "2026-06-01", "补交材料", "证99")]
    r3 = analyze(facts3, evs, today=date(2026, 12, 7))
    ok(any("引用了证据 证99" in p["what"] and p["lv"] == "✘" for p in r3["probs"]),
       "查得出引用不存在的证据（证99）")

    print("\n例子 4：证明目的、类型、页数")
    ok(any(p["cat"] == "证明目的" and p["who"] == "证5" and p["lv"] == "⚠" for p in res["probs"]),
       "证5 没写证明目的 → 报 ⚠")
    ok(any(p["cat"] == "类型" and p["who"] == "证7" and p["lv"] == "✘" for p in res["probs"]),
       "证7 类型「财务凭证」不在六类 → 报 ✘")
    ok(any(p["cat"] == "页数" and p["who"] == "证8" and p["lv"] == "✘" for p in res["probs"]),
       "证8 页数 -2 → 报 ✘")

    print("\n例子 5：举证期限（05-20）")
    ok(res["late_set"] == {"证6", "证7", "证9"},
       f"证6、证7、证9 最早由 05-25 的回函引用，晚于期限 → 已过举证期限（实际 {sorted(res['late_set'])}）")
    ok(any(p["cat"] == "举证期限" and "超 5 天" in p["what"] for p in res["probs"]),
       "05-25 比 05-20 超 5 天")
    ok(any(p["cat"] == "举证期限" and "超 29 天" in p["what"] for p in res["probs"]),
       "06-18 比 05-20 超 29 天")
    r5 = analyze(facts, evs, deadline=date(2026, 6, 30), today=date(2026, 12, 7))
    ok(not r5["late_set"], "期限改成 06-30 后没有证据逾期")

    print("\n例子 6：日期认不出、日期倒挂")
    ok(any(p["cat"] == "日期" and "认不出" in p["what"] for p in res["probs"]),
       "「4月上旬」 → 报日期认不出")
    ok(any(p["cat"] == "日期" and "日期倒挂" in p["what"] for p in res["probs"]),
       "序号 3（04-20）排在序号 4（04-02）前面 → 报日期倒挂")
    r6 = analyze(facts, evs, filing=date(2026, 6, 18), hearing=date(2026, 3, 2),
                 today=date(2026, 12, 7))
    ok(any(p["cat"] == "参数" and "早于立案日" in p["what"] for p in r6["probs"]),
       "开庭日早于立案日 → 报 ⚠")

    print("\n例子 7：类型别名归一、编号归一")
    ok(norm_type("电子证据") == "电子数据", "电子证据 → 电子数据")
    ok(norm_type("鉴定结论") == "鉴定意见", "鉴定结论 → 鉴定意见")
    ok(norm_type("证人证词") == "证人证言", "证人证词 → 证人证言")
    ok(norm_type("合同") == "", "「合同」不硬归成书证（认不出）")
    ok(norm_no(" 证 1 ") == "证1", "编号「 证 1 」归一成「证1」")
    ok(norm_no(1.0) == "1", "Excel 里的数字编号 1.0 归一成「1」")

    print("\n例子 8：证据编号分隔")
    ok(split_nos("证1、证2,证3；证4") == ["证1", "证2", "证3", "证4"],
       "顿号、逗号、分号都能分隔")
    ok(split_nos("无") == [] and split_nos("") == [], "「无」和空按没有证据处理")

    print("\n例子 9：问题分级")
    ok(res["bad"] == 3, f"✘ 共 3 条（证1 重复、证7 类型、证8 页数负），实际 {res['bad']}")
    ok(res["warn"] >= 2, f"⚠ 至少 2 条（证5 无证明目的、证20 未引用），实际 {res['warn']}")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：排序、间隔、跨度、关键节点、重复编号、引用、证明目的、类型、页数、"
          "举证期限、日期倒挂都对。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out_dir.mkdir(parents=True, exist_ok=True)
    f1 = hk.new_path(out_dir / "事实清单.xlsx")
    f2 = hk.new_path(out_dir / "证据清单.xlsx")

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    wb = Workbook()
    ws = wb.active
    ws.title = "事实"
    ws["A1"] = "事实清单（示例，日期和内容是编的；序号 3 和 4 故意写反了）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["序号", "日期", "事件", "涉及方", "证据编号", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    rows = [
        (1, date(2026, 3, 2), "法院立案受理", "法院、甲方", "", "立案日"),
        (2, date(2026, 3, 15), "双方签订购销合同，约定价款 30 万元", "甲方、乙方", "证1、证2", ""),
        (3, date(2026, 4, 20), "乙方提出质量异议，主张货物不符合约定", "乙方", "证4", "和序号 4 写反了"),
        (4, date(2026, 4, 2), "甲方交付货物，乙方签收", "甲方、乙方", "证3、证8", ""),
        (5, date(2026, 5, 10), "甲方发出催款函", "甲方", "证5", ""),
        (6, date(2026, 5, 25), "乙方回函拒付全部货款", "乙方", "证6、证7", "乙方主张质量问题"),
        (7, date(2026, 6, 18), "开庭审理，当庭提交补充协议", "法院", "证1、证3、证9", "开庭日"),
        (8, "4月上旬", "双方电话沟通质量问题", "甲方、乙方", "证7", "电话沟通"),
    ]
    for i, r in enumerate(rows, 4):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j == 2 and isinstance(v, date):
                c.number_format = "yyyy-mm-dd"
    for j, w in enumerate([6, 12, 42, 16, 16, 24], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws["A14"] = ("提示：跑 build 时加 --filing 2026-03-02 --hearing 2026-06-18 "
                 "--evidence-deadline 2026-05-20，就能看到关键节点和逾期提醒。")
    ws.merge_cells("A14:F14")
    wb.save(str(f1))

    wb2 = Workbook()
    ws2 = wb2.active
    ws2.title = "证据"
    ws2["A1"] = "证据清单（示例；证1 重复登记、证9 只被事实引用没登记、证11 类型不对、证12 页数是负的）"
    ws2["A1"].font = Font(bold=True, size=12)
    head2 = ["证据编号", "名称", "类型", "页数", "来源", "证明目的", "是否原件", "备注"]
    for j, h in enumerate(head2, 1):
        c = ws2.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    evs = [
        ("证1", "购销合同", "书证", 12, "甲方", "证明双方买卖合同关系及价款 30 万元", "是", ""),
        ("证2", "订单确认单", "书证", 3, "甲方", "证明订单内容与合同一致", "是", ""),
        ("证3", "送货单及签收记录", "书证", 5, "甲方", "证明甲方已按约交付货物、乙方签收", "否", "复印件"),
        ("证4", "质量检验报告", "鉴定意见", 8, "乙方", "证明货物不符合约定质量标准", "是", ""),
        ("证5", "催款函及快递单", "书证", 4, "甲方", "证明甲方已书面催告", "是", ""),
        ("证6", "乙方回函", "书证", 2, "乙方", "证明乙方拒付货款", "是", "晚于举证期限"),
        ("证7", "微信聊天记录", "电子数据", 15, "甲方", "证明双方沟通过违约责任", "否", "手机原始载体待核"),
        ("证8", "证人王某证言", "证人证言", 2, "甲方", "证明交付时货物完好", "是", ""),
        ("证1", "购销合同（重复登记）", "书证", 12, "甲方", "同上", "否", "重复登记"),
        ("证10", "现场勘验照片", "勘验笔录", 6, "法院", "", "是", "没写证明目的"),
        ("证11", "银行流水", "财务凭证", 20, "甲方", "证明乙方未付款", "是", "类型不在六类里"),
        ("证12", "补充协议", "书证", -2, "双方", "证明价款变更条款", "是", "页数写错了"),
        ("证13", "往来邮件", "电子数据", 9, "甲方", "证明磋商过程", "否", "没有被任何事实引用"),
    ]
    for i, r in enumerate(evs, 4):
        for j, v in enumerate(r, 1):
            c = ws2.cell(i, j, v)
            if j == 4:
                c.number_format = "0"
    for j, w in enumerate([12, 26, 12, 8, 12, 40, 10, 24], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    wb2.save(str(f2))

    print(f"已存：{f1}（工作表「事实」8 条）")
    print(f"已存：{f2}（工作表「证据」13 行，12 个编号）")
    print("手算：03-02 → 03-15 间隔 13 天，03-15 → 04-02 间隔 18 天，04-02 → 04-20 间隔 18 天，"
          "05-10 → 05-25 间隔 15 天；03-02 到 06-18 跨度 108 天。")
    print("故意留的问题：证1 重复登记、证9 被引用但没登记、证10 没写证明目的、"
          "证11 类型不对、证12 页数 -2、证13 没被引用、05-25 晚于举证期限、序号 3/4 日期倒挂、"
          "「4月上旬」认不出。")
    print("\n接着跑：")
    print(f"  build {f1.name} {f2.name} --filing 2026-03-02 --hearing 2026-06-18 "
          f"--evidence-deadline 2026-05-20")
    print("　　　　check（内置例子自检）")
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
    try:
        from datetime import date as _d
        if (_d(2026, 3, 2) - _d(2026, 3, 15)).days != -13:
            ok = False
            print("日期相减算得不对，Python 环境有问题")
    except Exception:  # noqa: BLE001
        ok = False
        print("标准库 datetime 用不了")
    print("只用 openpyxl 和标准库（datetime 算间隔），不需要 pandas、numpy。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="aj.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("build", help="出时间轴、证据目录、核对清单三份 Excel")
    c.add_argument("facts", help="事实清单（xlsx/csv：日期、事件、涉及方、证据编号）")
    c.add_argument("evidence", help="证据清单（xlsx/csv：证据编号、名称、类型、页数、来源、证明目的、是否原件）")
    c.add_argument("--fact-sheet", help="事实清单在 Excel 的第几张表")
    c.add_argument("--ev-sheet", help="证据清单在 Excel 的第几张表")
    c.add_argument("--filing", help="立案日，如 2026-03-02")
    c.add_argument("--hearing", help="开庭日，如 2026-06-18")
    c.add_argument("--evidence-deadline", help="举证期限（最后一天），如 2026-05-20")
    c.add_argument("--today", help="按哪天算距今天数（默认今天）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="不带文件=内置例子自检；带文件=体检表本身")
    c.add_argument("files", nargs="*", help="事实清单、证据清单（给一个也行，同目录会顺带找另一个）")
    c.add_argument("--fact-sheet", help="事实清单在 Excel 的第几张表")
    c.add_argument("--ev-sheet", help="证据清单在 Excel 的第几张表")
    c.add_argument("--filing", help="立案日")
    c.add_argument("--hearing", help="开庭日")
    c.add_argument("--evidence-deadline", help="举证期限（最后一天）")
    c.add_argument("--today", help="体检用的基准日（默认今天）")

    c = s.add_parser("sample", help="造示例：事实清单.xlsx + 证据清单.xlsx")
    c.add_argument("--out-dir", help="存到哪个目录（默认当前目录）")
    return hk.run(p, {"build": cmd_build, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
