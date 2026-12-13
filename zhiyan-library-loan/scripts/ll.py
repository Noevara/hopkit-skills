"""图书借阅台账：读图书目录（书号、书名、作者、类别、册数、单价、位置）和借阅记录（书号、册号、
借阅人、借出日、应还日、归还日、续借次数、状态），算在借、可借、逾期天数和罚金（每天多少钱、
封顶多少都可调），按借阅人和类别汇总，查同一册重复借出、超续借次数、丢失未赔；出台阅台账 Excel、
逾期清单和催还通知。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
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

DISCLAIM = ("借阅台账只按表里的日期和册数算：罚金标准、封顶、可续借次数以借阅制度为准，脚本按你给的参数算；"
            "丢失赔偿按目录单价算，实际赔多少由图书馆定。")

RATE = 0.5         # 逾期罚金：元 / 天
CAP = 20.0         # 单册罚金封顶：元
MAX_RENEW = 2      # 最多续借次数
# ---------- 表头 ----------

BOOK_ALIASES = {
    "no": ("书号", "图书编号", "图书号", "isbn", "isbn号", "编号", "索书号"),
    "title": ("书名", "图书名称", "题名", "著作名", "名称"),
    "author": ("作者", "著者", "编著", "编者", "责任人"),
    "category": ("类别", "分类", "类目", "图书类别", "图书分类", "分类号", "大类"),
    "copies": ("册数", "数量", "馆藏册数", "藏书量", "总册数", "复本数", "复本"),
    "price": ("单价", "定价", "价格", "图书定价", "金额", "码洋"),
    "place": ("位置", "存放位置", "馆藏位置", "书架", "架位", "书库", "排架号"),
    "note": ("备注", "说明", "备注说明"),
}
BOOK_ORDER = ["no", "title", "author", "category", "copies", "price", "place", "note"]

LOAN_ALIASES = {
    "book_no": ("书号", "图书编号", "图书号", "isbn", "isbn号", "编号", "索书号"),
    "copy_no": ("册号", "册次", "条码号", "馆藏号", "副本号", "书刊条码", "册"),
    "borrower": ("借阅人", "借书人", "读者", "读者姓名", "姓名", "借阅者", "借书证号"),
    "borrow": ("借出日", "借出日期", "借阅日", "借阅日期", "借书日期", "借出时间", "借书日"),
    "due": ("应还日", "应还日期", "归还期限", "应归还日", "到期日", "应归还日期", "还书期限"),
    "ret": ("归还日", "归还日期", "实际归还日", "还书日", "还书日期", "实际还书日"),
    "renew": ("续借次数", "已续借", "续借", "续借了几次", "续借数"),
    "status": ("状态", "借阅状态", "图书状态", "当前状态"),
    "note": ("备注", "说明", "备注说明"),
}
LOAN_ORDER = ["book_no", "copy_no", "borrower", "borrow", "due", "ret", "renew", "status", "note"]

BOOK_NAME = {"no": "书号", "title": "书名", "author": "作者", "category": "类别", "copies": "册数",
             "price": "单价", "place": "位置", "note": "备注"}
LOAN_NAME = {"book_no": "书号", "copy_no": "册号", "borrower": "借阅人", "borrow": "借出日",
             "due": "应还日", "ret": "归还日", "renew": "续借次数", "status": "状态", "note": "备注"}

DATE_FIELDS = {"borrow": "借出日", "due": "应还日", "ret": "归还日"}

ST_LOST = ("丢失", "遗失", "已丢失", "报失", "损毁", "报废", "丢失赔偿")
ST_RET = ("已归还", "已还", "归还", "已还书", "还书", "已归还完成")

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
EXCEL_EPOCH = date(1899, 12, 30)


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


def score_book(cols):
    return (len(cols) + (4 if "no" in cols else 0) + (3 if "title" in cols else 0)
            + (2 if "copies" in cols else 0) + (1 if "price" in cols else 0))


def score_loan(cols):
    return (len(cols) + (4 if "book_no" in cols else 0) + (4 if "borrower" in cols else 0)
            + (3 if "borrow" in cols else 0) + (3 if "due" in cols else 0))


def find_header(rows, kind):
    aliases, order = (BOOK_ALIASES, BOOK_ORDER) if kind == "book" else (LOAN_ALIASES, LOAN_ORDER)
    score = score_book if kind == "book" else score_loan
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, aliases, order)
        sc = score(cols)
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
    if s.isdigit() and 20000 <= int(s) <= 80000:
        return EXCEL_EPOCH + timedelta(days=int(s))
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
    s = s.replace("（", "(").replace("）", ")").replace("%", "").replace(" ", "").replace("　", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--", "待定"):
        return None
    s = s.replace("元", "").replace("册", "").replace("本", "")
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)\s*(万|千)?", s)
    if not m:
        return None
    x = float(m.group(1)) * {"万": 1e4, "千": 1e3}.get(m.group(2) or "", 1)
    return -x if neg else x


def fmt_d(d):
    return "" if d is None else d.isoformat()


def money(x, dash="—"):
    return dash if x is None else f"{x:,.2f}"


def r2(x):
    return None if x is None else round(float(x) + 1e-9, 2)


# ---------- 解析 ----------

def parse_catalog(rows, hrow, cols):
    out, dup = {}, []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        no = str(g("no") or "").strip()
        if no in ("合计", "小计", "总计") or not any(str(v if v is not None else "").strip() for v in row):
            continue
        if not no:
            continue
        rec = {
            "row": i + 1, "no": no,
            "title": str(g("title") or "").strip(),
            "author": str(g("author") or "").strip(),
            "category": str(g("category") or "").strip() or "未分类",
            "copies": to_num(g("copies")),
            "price": to_num(g("price")),
            "place": str(g("place") or "").strip(),
            "note": str(g("note") or "").strip(),
        }
        if no in out:
            dup.append(no)
            out[no]["copies"] = (out[no]["copies"] or 0) + (rec["copies"] or 0)
            continue
        out[no] = rec
    return out, dup


def parse_loans(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        book_no = str(g("book_no") or "").strip()
        borrower = str(g("borrower") or "").strip()
        if book_no in ("合计", "小计", "总计") or not any(str(v if v is not None else "").strip() for v in row):
            continue
        rec = {
            "row": i + 1, "book_no": book_no, "copy_no": str(g("copy_no") or "").strip(),
            "borrower": borrower, "bad": [], "status_raw": str(g("status") or "").strip(),
            "note": str(g("note") or "").strip(),
        }
        for role, label in DATE_FIELDS.items():
            v = g(role)
            rec[role] = parse_date(v)
            raw = str(v if v is not None else "").strip()
            if raw and rec[role] is None:
                rec["bad"].append((role, raw))
        renew = to_num(g("renew"))
        rec["renew"] = int(renew) if renew is not None else 0
        out.append(rec)
    return out


# ---------- 计算 ----------

def loan_state(rec):
    t = norm(rec["status_raw"])
    if any(k in t for k in ST_LOST):
        return "丢失"
    if rec["ret"] is not None:
        return "已归还"
    if t and not any(k in t for k in ST_RET):
        return "在借"   # 合同上「续借」「超期」也都还是在借
    return "在借"


def copy_key(rec, books):
    if rec["copy_no"]:
        return (rec["book_no"], rec["copy_no"])
    b = books.get(rec["book_no"])
    if b and (b["copies"] or 0) <= 1:
        return (rec["book_no"], "")
    return (rec["book_no"], f"#{rec['row']}")


def compute(books, loans, today, rate=RATE, cap=CAP, max_renew=MAX_RENEW):
    out = []
    for rec in loans:
        d = dict(rec)
        b = books.get(rec["book_no"])
        d["title"] = b["title"] if b else ""
        d["category"] = b["category"] if b else "（目录里没有）"
        d["price"] = b["price"] if b else None
        d["state"] = loan_state(rec)
        d["dup"] = False
        d["renew_over"] = rec["renew"] > max_renew

        due = rec["due"]
        if d["state"] == "丢失":
            d["days"] = None
            d["fine"] = 0.0
            d["comp"] = r2(d["price"]) if d["price"] is not None else None
        else:
            d["comp"] = None
            if due is None:
                d["days"] = None
                d["fine"] = 0.0
            else:
                end = rec["ret"] if rec["ret"] is not None else today
                d["days"] = max((end - due).days, 0)
                d["fine"] = r2(min(d["days"] * rate, cap)) if d["days"] > 0 else 0.0
        out.append(d)

    # 同一册被两人同时借出（未归还、未丢失）
    seen = {}
    for d in out:
        if d["state"] != "在借":
            continue
        k = copy_key(d, books)
        if k[1].startswith("#"):
            continue
        seen.setdefault(k, []).append(d)
    for k, lst in seen.items():
        if len(lst) > 1:
            for d in lst:
                d["dup"] = True

    # 每本书的在借、丢失、可借
    stats = []
    for no, b in books.items():
        act = [d for d in out if d["book_no"] == no and d["state"] == "在借"]
        lost = [d for d in out if d["book_no"] == no and d["state"] == "丢失"]
        copies = b["copies"] or 0
        stats.append({
            "no": no, "title": b["title"], "author": b["author"], "category": b["category"],
            "copies": copies, "active": len(act), "lost": len(lost),
            "avail": copies - len(act) - len(lost),
            "borrowers": "、".join(sorted({d["borrower"] for d in act if d["borrower"]})),
            "place": b["place"], "price": b["price"],
        })
    stats.sort(key=lambda x: x["no"])

    active = [d for d in out if d["state"] == "在借"]
    lost_list = [d for d in out if d["state"] == "丢失"]
    overdue = sorted([d for d in active if (d["days"] or 0) > 0],
                     key=lambda d: (-(d["days"] or 0), -(d["fine"] or 0), d["borrower"]))

    by_person = {}
    for d in out:
        p = by_person.setdefault(d["borrower"] or "（没写借阅人）", {
            "name": d["borrower"] or "（没写借阅人）", "n": 0, "active": 0, "overdue": 0,
            "days": 0, "fine": 0.0, "comp": 0.0, "lost": 0})
        p["n"] += 1
        if d["state"] == "在借":
            p["active"] += 1
        if (d["days"] or 0) > 0:
            p["overdue"] += 1
            p["days"] += d["days"]
        p["fine"] += d["fine"] or 0
        if d["state"] == "丢失":
            p["lost"] += 1
            p["comp"] += d["comp"] or 0
    people = sorted(by_person.values(), key=lambda x: (-x["active"], -(x["fine"] + x["comp"]), x["name"]))

    by_cat = {}
    for s in stats:
        c = by_cat.setdefault(s["category"], {
            "category": s["category"], "titles": 0, "copies": 0, "active": 0,
            "avail": 0, "lost": 0, "loans": 0, "overdue": 0, "fine": 0.0})
        c["titles"] += 1
        c["copies"] += s["copies"]
        c["active"] += s["active"]
        c["avail"] += s["avail"]
        c["lost"] += s["lost"]
    for d in out:
        c = by_cat.setdefault(d["category"], {
            "category": d["category"], "titles": 0, "copies": 0, "active": 0,
            "avail": 0, "lost": 0, "loans": 0, "overdue": 0, "fine": 0.0})
        c["loans"] += 1
        if (d["days"] or 0) > 0:
            c["overdue"] += 1
        c["fine"] += d["fine"] or 0
    cats = sorted(by_cat.values(), key=lambda x: (-x["loans"], x["category"]))

    return {
        "loans": out, "books": stats, "people": people, "cats": cats,
        "active": len(active), "lost": len(lost_list), "total_copies": sum(s["copies"] for s in stats),
        "avail": sum(s["avail"] for s in stats),
        "fine": r2(sum(d["fine"] or 0 for d in out)),
        "fine_active": r2(sum(d["fine"] or 0 for d in active)),
        "fine_returned": r2(sum(d["fine"] or 0 for d in out if d["state"] == "已归还")),
        "comp": r2(sum(d["comp"] or 0 for d in lost_list)),
        "overdue": overdue, "lost_list": lost_list,
        "dup": [d for d in out if d["dup"]],
        "renew_over": [d for d in out if d["renew_over"]],
    }


def validate(books, loans, dup_books, model, today, max_renew=MAX_RENEW):
    prob = []

    def add(lv, who, rn, what, fix):
        prob.append((lv, who, rn, what, fix))

    multi_no_copy = set()
    for d in model["loans"]:
        b = books.get(d["book_no"])
        if not d["book_no"]:
            add("✘", "（没写书号）", d["row"], "缺书号", "每行都要写书号，才能对上目录、算可借册数")
        elif b is None:
            add("✘", d["borrower"] or d["book_no"], d["row"],
                f"书号「{d['book_no']}」在图书目录里找不到", "先在目录里补这本书，或者核对书号是不是写错了")
        if not d["borrower"]:
            add("⚠", d["book_no"], d["row"], "缺借阅人", "补上借阅人：按人汇总和催还都靠它")
        for role, raw in d["bad"]:
            add("✘", d["borrower"] or d["book_no"], d["row"],
                f"「{DATE_FIELDS[role]}」认不出日期：{raw}",
                "改成 2026-04-10 这样（或 Excel 日期格式、2026年4月10日、20260410）；"
                "确实没有的留空，别写「无」「待定」")
        if d["due"] is None and not any(b[0] == "due" for b in d["bad"]):
            add("✘", d["borrower"] or d["book_no"], d["row"], "缺应还日",
                "补上应还日：逾期天数和罚金全靠它")
        if d["borrow"] and d["due"] and d["due"] < d["borrow"]:
            add("✘", d["borrower"] or d["book_no"], d["row"],
                f"应还日 {fmt_d(d['due'])} 早于借出日 {fmt_d(d['borrow'])}", "日期倒挂了，多半是年份写错")
        if d["ret"] and d["borrow"] and d["ret"] < d["borrow"]:
            add("✘", d["borrower"] or d["book_no"], d["row"],
                f"归还日 {fmt_d(d['ret'])} 早于借出日 {fmt_d(d['borrow'])}", "归还不可能早于借出，核对日期")
        if d["status_raw"] and not any(k in norm(d["status_raw"]) for k in ST_LOST + ST_RET) \
                and norm(d["status_raw"]) not in ("在借", "借出", "已借出", "超期", "逾期", "续借"):
            add("⚠", d["borrower"] or d["book_no"], d["row"],
                f"状态写的是「{d['status_raw']}」，认不出", "状态写：在借 / 已归还 / 丢失（或直接留空，按归还日推）")
        if d["state"] == "丢失" and d["ret"] is not None:
            add("⚠", d["borrower"] or d["book_no"], d["row"],
                f"状态是丢失，却填了归还日 {fmt_d(d['ret'])}", "丢了就按丢失赔；找到了就把状态改回已归还")
        if d["state"] == "丢失" and d["price"] is None:
            add("✘", d["borrower"] or d["book_no"], d["row"], "丢了但目录里没有单价，赔不出来",
                "在图书目录里补上这本书的单价，再跑一次")
        if d["renew_over"]:
            add("✘", d["borrower"] or d["book_no"], d["row"],
                f"续借 {d['renew']} 次，超过 {max_renew} 次上限", "标「超续借次数」：要么让读者还书，要么按制度补办续借")
        if d["dup"]:
            add("✘", d["borrower"] or d["book_no"], d["row"],
                f"同一册（{d['book_no']} {d['copy_no'] or '未填册号'}）被两人同时借出",
                "先确认书到底在谁手上：还回来的那笔补归还日，或者把重复登记删掉")
        b = books.get(d["book_no"])
        if b and not d["copy_no"] and (b["copies"] or 0) > 1:
            multi_no_copy.add(d["book_no"])
        if d["borrow"] and d["borrow"] > today:
            add("⚠", d["borrower"] or d["book_no"], d["row"], f"借出日 {fmt_d(d['borrow'])} 还在将来",
                "预约借书还没取走的，等实际借出再登记")

    for no in sorted(multi_no_copy):
        b = books[no]
        add("⚠", no, b["row"], f"《{b['title']}》有 {b['copies']:g} 册，借阅记录里没填册号",
            "没册号就查不出同一册被两人同时借走；借阅记录里加一列「册号」（或条码号）")
    if dup_books:
        for no in dict.fromkeys(dup_books):
            b = books[no]
            add("⚠", no, b["row"], f"目录里书号「{no}」出现多行", "一本书一行，多出来的并进同一行，册数相加")

    for s in model["books"]:
        if s["copies"] <= 0:
            add("⚠", s["no"], None, f"《{s['title']}》册数是 {s['copies']:g}", "目录里册数要写正数")
        if s["avail"] < 0:
            add("✘", s["no"], None,
                f"《{s['title']}》在借 {s['active']} 册 + 丢失 {s['lost']} 册 > 目录册数 {s['copies']:g}",
                "核对书号和册号：同一册被登记了两次，或者目录册数少写了")
        if not s["price"]:
            add("·", s["no"], None, f"《{s['title']}》没填单价", "丢了要按单价赔，补上单价更省事")

    order = {"✘": 0, "⚠": 1, "·": 2}
    prob.sort(key=lambda p: (order[p[0]], p[2] if p[2] is not None else 99999))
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

def head_fill():
    from openpyxl.styles import PatternFill
    return PatternFill("solid", fgColor="DCE6F1")


def table_sheet(wb, title, head, rows_, widths, money_cols=(), int_cols=(), date_cols=(),
                pct_cols=(), center_cols=()):
    from openpyxl.styles import Alignment, Font
    from openpyxl.utils import get_column_letter
    sh = wb.create_sheet(title)
    for j, h in enumerate(head, 1):
        c = sh.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill()
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    sh.freeze_panes = "B2"
    for j, w in enumerate(widths, 1):
        sh.column_dimensions[get_column_letter(j)].width = w
    for r, vals in enumerate(rows_, 2):
        for j, v in enumerate(vals, 1):
            c = sh.cell(r, j, v)
            if j in date_cols:
                c.number_format = "yyyy-mm-dd"
            elif j in money_cols:
                c.number_format = "#,##0.00"
            elif j in pct_cols:
                c.number_format = "0%"
            elif j in int_cols:
                c.number_format = "#,##0"
            if j in center_cols:
                c.alignment = Alignment(horizontal="center")
    return sh


def ledger_xlsx(out, model, today, rate, cap, max_renew, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    grey = PatternFill("solid", fgColor="EDEDED")

    wb = Workbook()
    ws = wb.active
    ws.title = "借阅明细"
    ws["A1"] = f"图书借阅台账（按 {today.isoformat()} 算，罚金 {rate:g} 元/天、单册封顶 {cap:g} 元、可续借 {max_renew} 次）"
    ws["A1"].font = Font(bold=True, size=13)
    lines = [
        f"目录 {len(model['books'])} 种、{model['total_copies']:g} 册；借阅记录 {len(model['loans'])} 条："
        f"在借 {model['active']} 条、已归还 {sum(1 for d in model['loans'] if d['state'] == '已归还')} 条、"
        f"丢失 {model['lost']} 条",
        f"在借 {model['active']} 册，可借 {model['avail']:g} 册；逾期未还 {len(model['overdue'])} 条",
        f"罚金合计 {money(model['fine'])} 元（在借部分 {money(model['fine_active'])}、已还部分 {money(model['fine_returned'])}）；"
        f"丢失赔偿 {money(model['comp'])} 元",
        f"重复借出 {len(model['dup'])} 条、超续借次数 {len(model['renew_over'])} 条",
    ]
    if meta:
        lines += list(meta)
    for i, t in enumerate(lines, 2):
        ws.cell(i, 1, t)
    hrow = 2 + len(lines) + 1
    head = ["序号", "书号", "册号", "书名", "类别", "借阅人", "借出日", "应还日", "归还日",
            "续借次数", "状态", "逾期天数", "罚金(元)", "赔偿(元)", "标记", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(hrow, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill()
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.freeze_panes = ws.cell(hrow + 1, 5)
    for j, w in enumerate([5, 11, 9, 26, 10, 10, 11, 11, 11, 8, 8, 8, 10, 10, 22, 20], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    rows = sorted(model["loans"], key=lambda d: (d["borrow"] or date(2100, 1, 1), d["book_no"]))
    for r, d in enumerate(rows, hrow + 1):
        flags = []
        if d["dup"]:
            flags.append("重复借出")
        if d["renew_over"]:
            flags.append("超续借次数")
        if d["state"] == "丢失":
            flags.append("丢失赔偿")
        if d["state"] == "在借" and (d["days"] or 0) > 0:
            flags.append("逾期未还")
        vals = [r - hrow, d["book_no"], d["copy_no"], d["title"], d["category"], d["borrower"],
                d["borrow"], d["due"], d["ret"], d["renew"], d["state"], d["days"],
                d["fine"] if d["fine"] else None, d["comp"], "；".join(flags), d["note"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            if j in (7, 8, 9):
                c.number_format = "yyyy-mm-dd"
            elif j in (13, 14):
                c.number_format = "#,##0.00"
            if j in (1, 10, 11, 12):
                c.alignment = Alignment(horizontal="center")
        if d["dup"]:
            for j in (2, 3, 15):
                ws.cell(r, j).fill = red
        if d["renew_over"]:
            ws.cell(r, 10).fill = yellow
        if d["state"] == "丢失":
            ws.cell(r, 11).fill = grey
        elif d["state"] == "在借" and (d["days"] or 0) > 0:
            for j in (8, 12):
                ws.cell(r, j).fill = red

    table_sheet(wb, "图书状态",
                ["书号", "书名", "作者", "类别", "册数", "在借", "丢失", "可借", "在借人", "位置", "单价(元)"],
                [[s["no"], s["title"], s["author"], s["category"], s["copies"], s["active"],
                  s["lost"], s["avail"], s["borrowers"], s["place"], s["price"]] for s in model["books"]],
                [11, 26, 12, 10, 7, 7, 7, 7, 16, 14, 10],
                money_cols=(11,), int_cols=(5, 6, 7, 8), center_cols=(5, 6, 7, 8))

    table_sheet(wb, "按借阅人",
                ["借阅人", "借阅次数", "在借册数", "逾期记录", "逾期天数合计", "罚金(元)", "丢失册数", "赔偿(元)", "合计应缴(元)"],
                [[p["name"], p["n"], p["active"], p["overdue"], p["days"], p["fine"], p["lost"],
                  p["comp"], r2(p["fine"] + p["comp"])] for p in model["people"]],
                [12, 9, 9, 9, 12, 10, 9, 10, 12],
                money_cols=(6, 8, 9), int_cols=(2, 3, 4, 5, 7), center_cols=(2, 3, 4, 7))

    table_sheet(wb, "按类别",
                ["类别", "品种数", "总册数", "在借", "可借", "丢失", "借阅次数", "逾期记录", "罚金(元)"],
                [[c["category"], c["titles"], c["copies"], c["active"], c["avail"], c["lost"],
                  c["loans"], c["overdue"], c["fine"]] for c in model["cats"]],
                [14, 8, 8, 7, 7, 7, 9, 9, 10],
                money_cols=(9,), int_cols=(2, 3, 4, 5, 6, 7, 8), center_cols=(2, 3, 4, 5, 6, 7, 8))

    sh = table_sheet(wb, "逾期清单",
                     ["序号", "借阅人", "书号", "书名", "册号", "应还日", "逾期天数", "罚金(元)", "状态", "建议"],
                     [], [6, 11, 11, 26, 9, 11, 9, 10, 8, 34],
                     money_cols=(8,), date_cols=(6,), center_cols=(1, 7, 9))
    for r, d in enumerate(model["overdue"], 2):
        adv = "今天通知：还书或按制度续借；再拖下去罚金继续累加（封顶前）"
        if d["fine"] is not None and abs(d["fine"] - cap) < 1e-9:
            adv = f"罚金已封顶 {cap:g} 元：尽快回收，并按规定处理"
        vals = [r - 1, d["borrower"], d["book_no"], d["title"], d["copy_no"], d["due"],
                d["days"], d["fine"], d["state"], adv]
        for j, v in enumerate(vals, 1):
            sh.cell(r, j, v)
        if (d["days"] or 0) >= 30:
            for j in (6, 7, 8):
                sh.cell(r, j).fill = red
        elif (d["days"] or 0) > 0:
            for j in (7, 8):
                sh.cell(r, j).fill = yellow
    if not model["overdue"]:
        sh.cell(2, 1, "—")
        sh.cell(2, 2, "没有逾期未还的图书")

    sh = table_sheet(wb, "丢失赔偿",
                     ["借阅人", "书号", "书名", "册号", "单价(元)", "赔偿金额(元)", "备注"],
                     [], [12, 11, 26, 9, 10, 12, 28], money_cols=(5, 6))
    for r, d in enumerate(model["lost_list"], 2):
        vals = [d["borrower"], d["book_no"], d["title"], d["copy_no"], d["price"],
                d["comp"], "按目录单价赔偿；收到赔款后从馆藏里核销这一册"]
        for j, v in enumerate(vals, 1):
            sh.cell(r, j, v)
    if not model["lost_list"]:
        sh.cell(2, 1, "—")
        sh.cell(2, 2, "没有丢失记录")

    wb.save(str(out))


def write_notice(out, model, today, rate, cap):
    lines = [f"催还通知（按 {today.isoformat()} 算，罚金 {rate:g} 元/天、单册封顶 {cap:g} 元）"]
    if not model["overdue"]:
        lines += ["", "目前没有逾期未还的图书。"]
    else:
        cur = None
        for d in model["overdue"]:
            if d["borrower"] != cur:
                cur = d["borrower"]
                lines += ["", f"【{cur or '（没写借阅人）'}】"]
            lines.append(f"  《{d['title'] or d['book_no']}》（{d['book_no']} {d['copy_no']}）"
                         f"应还 {fmt_d(d['due'])}，已逾期 {d['days']} 天，罚金 {money(d['fine'])} 元")
        lines += ["", f"共 {len(model['overdue'])} 册逾期，罚金合计 {money(model['fine_active'])} 元。",
                  "请尽快还书或办理续借；丢失的按目录单价赔偿。"]
    out.write_text("\n".join(lines) + "\n", encoding="utf-8")


# ---------- 命令 ----------

def base_date(a):
    if getattr(a, "today", None):
        d = parse_date(a.today)
        if d is None:
            raise hk.UserError("--today 要写成 2026-04-20 这样")
        return d
    return date.today()


def pick_sheet(sheets, kind, skip=None):
    best = None
    for name, rows in sheets:
        if skip is not None and name == skip:
            continue
        hrow, cols = find_header(rows, kind)
        if hrow is None:
            continue
        sc = score_book(cols) if kind == "book" else score_loan(cols)
        if kind == "loan" and not ("book_no" in cols and ("borrower" in cols or "due" in cols)):
            continue
        if best is None or sc > best[0]:
            best = (sc, name, rows, hrow, cols)
    return best


def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    sheets = open_book(f)
    bk = pick_sheet(sheets, "book")
    if bk is None or "no" not in bk[4] or "title" not in bk[4]:
        raise hk.UserError("没认出图书目录：表头至少要有 书号 和 书名 两列，表头放在前几行，别合并单元格")
    _, book_sheet, brows, bhrow, bcols = bk
    books, dup_books = parse_catalog(brows, bhrow, bcols)
    if not books:
        raise hk.UserError("目录表头认出来了，但一本书也没读到：检查是不是从表头下面就开始空着")

    loan_src = ""
    if getattr(a, "loans", None):
        lf = hk.need_file(a.loans, ".xlsx", ".xlsm", ".csv", ".xls")
        ls = pick_sheet(open_book(lf), "loan")
        if ls is None:
            raise hk.UserError("--loans 这个文件里没认出借阅记录：表头要有 书号、借阅人、借出日、应还日")
        _, loan_sheet, lrows, lhrow, lcols = ls
        loan_src = f"{lf.name} · {loan_sheet}"
    else:
        ls = pick_sheet(sheets, "loan", skip=book_sheet)
        if ls is None:
            raise hk.UserError("没认出借阅记录：同一个 Excel 里要有第二张表（表头：书号、借阅人、借出日、应还日），"
                               "或者用 --loans 指定借阅记录文件")
        _, loan_sheet, lrows, lhrow, lcols = ls
        loan_src = f"{f.name} · {loan_sheet}"
    loans = parse_loans(lrows, lhrow, lcols)
    if not loans:
        raise hk.UserError("借阅记录表头认出来了，但一条记录也没读到")

    today = base_date(a)
    rate = float(a.rate) if getattr(a, "rate", None) is not None else RATE
    cap = float(a.cap) if getattr(a, "cap", None) is not None else CAP
    max_renew = int(a.max_renew) if getattr(a, "max_renew", None) is not None else MAX_RENEW
    if rate < 0 or cap < 0 or max_renew < 0:
        raise hk.UserError("--rate、--cap、--max-renew 都不能是负数")
    model = compute(books, loans, today, rate, cap, max_renew)
    prob = validate(books, loans, dup_books, model, today, max_renew)
    return (f, book_sheet, loan_sheet, books, loans, model, prob, today, rate, cap,
            max_renew, loan_src, bcols, lcols)


def cmd_ledger(a):
    (f, book_sheet, loan_sheet, books, loans, model, prob, today, rate, cap,
     max_renew, loan_src, bcols, lcols) = load(a)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(out_dir / "借阅台账.xlsx")
    txt = hk.new_path(out_dir / "催还通知.txt")

    meta = [f"数据来源：{f.name}（目录表「{book_sheet}」、借阅表「{loan_sheet}」）"
            f"；按 {today.isoformat()} 算，表改过之后要重新跑。"]
    ledger_xlsx(xls, model, today, rate, cap, max_renew, meta)
    write_notice(txt, model, today, rate, cap)

    bad = [p for p in prob if p[0] == "✘"]
    warn = [p for p in prob if p[0] == "⚠"]
    print(f"读表：{f.name}（目录「{book_sheet}」、借阅「{loan_sheet}」）　"
          f"目录 {len(model['books'])} 种 {model['total_copies']:g} 册　借阅记录 {len(loans)} 条")
    print(f"基准日 {today.isoformat()}　罚金 {rate:g} 元/天　单册封顶 {cap:g} 元　可续借 {max_renew} 次")
    print("认出目录列：" + "、".join(BOOK_NAME[r] for r in BOOK_ORDER if r in bcols))
    print("认出借阅列：" + "、".join(LOAN_NAME[r] for r in LOAN_ORDER if r in lcols))

    print(f"\n一、在借与可借")
    print(f"  在借 {model['active']} 册，可借 {model['avail']:g} 册（总 {model['total_copies']:g} 册，"
          f"丢失 {model['lost']} 册）")
    neg = [s for s in model["books"] if s["avail"] < 0]
    if neg:
        print("  ✘ 有 " + "、".join(f"《{s['title']}》超借 {-s['avail']:g} 册" for s in neg) + "，先查册号")

    print(f"\n二、逾期未还（{len(model['overdue'])} 册，罚金 {money(model['fine_active'])} 元）")
    if model["overdue"]:
        rows = [[d["borrower"], d["book_no"], d["title"][:16], d["copy_no"], fmt_d(d["due"]),
                 d["days"], money(d["fine"])] for d in model["overdue"][:12]]
        print_table(["借阅人", "书号", "书名", "册号", "应还日", "逾期", "罚金"], rows)
        if len(model["overdue"]) > 12:
            print(f"  （还有 {len(model['overdue']) - 12} 册，见「逾期清单」）")
    else:
        print("  没有逾期未还的。")

    print(f"\n三、罚金与赔偿")
    print(f"  罚金合计 {money(model['fine'])} 元：在借逾期 {money(model['fine_active'])}、"
          f"已还但逾期 {money(model['fine_returned'])}")
    if model["lost_list"]:
        print(f"  丢失 {len(model['lost_list'])} 册，按单价赔 {money(model['comp'])} 元：" +
              "、".join(f"{d['borrower']}《{d['title']}》{money(d['comp'])}" for d in model["lost_list"][:6]))
    else:
        print("  没有丢失记录。")

    print(f"\n四、按借阅人（前 8 位）")
    if model["people"]:
        rows = [[p["name"], p["n"], p["active"], p["overdue"], p["days"], money(p["fine"]),
                 money(p["comp"])] for p in model["people"][:8]]
        print_table(["借阅人", "借阅", "在借", "逾期", "逾期天数", "罚金", "赔偿"], rows)
    else:
        print("  没有借阅记录。")

    if model["dup"]:
        print(f"\n重复借出 {len(model['dup'])} 条：" +
              "、".join(f"{d['book_no']} {d['copy_no']}（{d['borrower']}）" for d in model["dup"]))
    if model["renew_over"]:
        print(f"超续借次数 {len(model['renew_over'])} 条：" +
              "、".join(f"{d['borrower']}《{d['title']}》{d['renew']} 次" for d in model["renew_over"]))

    print(f"\n数据检查：✘ {len(bad)} 条，⚠ {len(warn)} 条" + ("（先跑 check 看怎么改）" if bad else ""))
    print("\n已生成：")
    print(f"  {xls}")
    print("    6 张表：借阅明细、图书状态、按借阅人、按类别、逾期清单、丢失赔偿")
    print(f"  {txt}")
    print(f"    逾期 {len(model['overdue'])} 册，按人分组，可直接打印或抄进消息")
    print("\n逾期天数按「归还日（没还的按今天）− 应还日」算，当天还不算逾期；罚金到封顶就不再涨。")
    return 0


def cmd_check(a):
    ok = selftest()
    if getattr(a, "file", None):
        print()
        try:
            (f, book_sheet, loan_sheet, books, loans, model, prob, today, rate, cap,
             max_renew, loan_src, bcols, lcols) = load(a)
        except hk.UserError as e:
            print(f"✘ 表读不了：{e}")
            return 2
        bad = [p for p in prob if p[0] == "✘"]
        warn = [p for p in prob if p[0] == "⚠"]
        info = [p for p in prob if p[0] == "·"]
        print(f"借阅数据检查：{f.name}（目录「{book_sheet}」、借阅「{loan_sheet}」）　"
              f"{len(loans)} 条记录　基准日 {today.isoformat()}")
        print("认出目录列：" + "、".join(BOOK_NAME[r] for r in BOOK_ORDER if r in bcols))
        print("认出借阅列：" + "、".join(LOAN_NAME[r] for r in LOAN_ORDER if r in lcols))
        print()

        def dump(items_, tag, head):
            if not items_:
                print(f"{tag} {head}（0）")
                return
            print(f"{tag} {head}（{len(items_)}）")
            for i, (lv, who, rn, what, fix) in enumerate(items_, 1):
                where = f"（第 {rn} 行）" if rn else ""
                print(f"  {i}. {who}{where}　{what}")
                print(f"     怎么改：{fix}")

        dump(bad, "✘", "必须改：不改的话在借、可借和罚金都会算错")
        print()
        dump(warn, "⚠", "留意：日期、册号或状态对不上")
        print()
        dump(info, "·", "看情况：提前知道总比临期才发现好")
        print(f"\n合计：{len(loans)} 条记录，✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
        if bad:
            print("先把 ✘ 改掉，再跑 ledger。")
        else:
            print("✘ 没有；可以跑 ledger 出借阅台账和催还通知。")
    return 0 if ok else 2


def _assert(cond, label, fails):
    print(f"  {'✓' if cond else '✗'} {label}")
    if not cond:
        fails.append(label)
    return bool(cond)


def _mk(book_rows, loan_rows, today=date(2026, 4, 20), rate=RATE, cap=CAP, max_renew=MAX_RENEW):
    books = {}
    for i, (no, title, cat, copies, price) in enumerate(book_rows, 1):
        books[no] = {"row": i, "no": no, "title": title, "author": "", "category": cat,
                     "copies": copies, "price": price, "place": "", "note": ""}
    loans = []
    for i, r in enumerate(loan_rows, 1):
        rec = {"row": i, "book_no": r[0], "copy_no": r[1], "borrower": r[2],
               "borrow": r[3], "due": r[4], "ret": r[5], "renew": r[6] if len(r) > 6 else 0,
               "status_raw": r[7] if len(r) > 7 else "", "note": "", "bad": []}
        loans.append(rec)
    return compute(books, loans, today, rate, cap, max_renew), books


def selftest():
    print("内置自检：用固定的几组小例子验算（不看你的表）")
    fails = []
    D = date

    # 1) 目录 3 种书共 5 册；逾期 10 天罚 5 元；未还逾期 20 天罚 10 元；在借 2、可借 3；甲 2 册
    m, _ = _mk(
        [("B001", "数据结构", "计算机", 2, 68.0),
         ("B002", "会计基础", "财经", 2, 45.0),
         ("B003", "管理学", "管理", 1, 52.0)],
        [("B001", "01", "乙", D(2026, 3, 1), D(2026, 3, 31), D(2026, 4, 10)),
         ("B002", "01", "甲", D(2026, 3, 1), D(2026, 3, 31), None),
         ("B003", "01", "甲", D(2026, 4, 15), D(2026, 5, 15), None)],
    )
    print("① 逾期天数与罚金（日罚金 0.5 元、封顶 20 元）")
    _assert(m["loans"][0]["days"] == 10 and m["loans"][0]["fine"] == 5.0,
            "3/1 借、应还 3/31、4/10 归还 → 逾期 10 天，罚金 5.00 元", fails)
    _assert(m["loans"][1]["days"] == 20 and m["loans"][1]["fine"] == 10.0,
            "未还、应还 3/31、今天 4/20 → 逾期 20 天，罚金 10.00 元", fails)
    _assert(m["active"] == 2 and m["avail"] == 3,
            "5 册里在借 2 册、可借 3 册", fails)
    _assert(m["total_copies"] == 5 and len(m["books"]) == 3,
            "目录 3 种书共 5 册", fails)
    jia = next(p for p in m["people"] if p["name"] == "甲")
    _assert(jia["active"] == 2, "按借阅人汇总：甲在借 2 册", fails)
    jcs = {c["category"]: c for c in m["cats"]}
    _assert(jcs["计算机"]["copies"] == 2 and jcs["计算机"]["active"] == 0
            and jcs["财经"]["active"] == 1 and jcs["管理"]["avail"] == 0,
            "按类别汇总：计算机 2 册在借 0、财经在借 1、管理可借 0", fails)

    # 2) 封顶：逾期 60 天 × 0.5 = 30 → 封顶 20
    print("② 罚金封顶")
    m, _ = _mk([("B010", "长篇", "文学", 1, 30.0)],
               [("B010", "01", "丙", D(2026, 2, 1), D(2026, 3, 31), D(2026, 5, 30))])
    _assert(m["loans"][0]["days"] == 60 and m["loans"][0]["fine"] == 20.0,
            "逾期 60 天 × 0.5 = 30 元 → 封顶 20.00 元", fails)
    m, _ = _mk([("B011", "短篇", "文学", 1, 30.0)],
               [("B011", "01", "丙", D(2026, 2, 1), D(2026, 3, 31), D(2026, 4, 1))])
    _assert(m["loans"][0]["days"] == 1 and m["loans"][0]["fine"] == 0.5,
            "晚还 1 天 → 罚金 0.50 元", fails)
    m, _ = _mk([("B012", "到期日", "文学", 1, 30.0)],
               [("B012", "01", "丙", D(2026, 3, 1), D(2026, 4, 20), None)])
    _assert(m["loans"][0]["days"] == 0 and m["loans"][0]["fine"] == 0.0,
            "应还日就是今天 → 逾期 0 天，罚金 0", fails)

    # 3) 续借：最多 2 次，第 3 次标超续借次数
    print("③ 续借次数")
    m, _ = _mk([("B020", "续借书", "计算机", 3, 40.0)],
               [("B020", "01", "丁", D(2026, 3, 1), D(2026, 4, 30), None, 2),
                ("B020", "02", "戊", D(2026, 3, 1), D(2026, 4, 30), None, 3),
                ("B020", "03", "己", D(2026, 3, 1), D(2026, 4, 30), None, 1)])
    _assert(not m["loans"][0]["renew_over"] and m["loans"][1]["renew_over"]
            and not m["loans"][2]["renew_over"],
            "续借 2 次不报、第 3 次标「超续借次数」、1 次不报", fails)

    # 4) 同一册被两人同时借出
    print("④ 重复借出")
    m, _ = _mk([("B030", "被借两次", "管理", 2, 50.0)],
               [("B030", "01", "庚", D(2026, 4, 1), D(2026, 5, 1), None),
                ("B030", "01", "辛", D(2026, 4, 2), D(2026, 5, 2), None),
                ("B030", "02", "壬", D(2026, 4, 3), D(2026, 5, 3), None)])
    _assert(len(m["dup"]) == 2 and all(d["copy_no"] == "01" for d in m["dup"]),
            "B030 01 册被庚、辛同时借出 → 两条都标「重复借出」，02 册不标", fails)
    m, _ = _mk([("B031", "单册", "管理", 1, 50.0)],
               [("B031", "", "庚", D(2026, 4, 1), D(2026, 5, 1), None),
                ("B031", "", "辛", D(2026, 4, 2), D(2026, 5, 2), None)])
    _assert(len(m["dup"]) == 2, "只有 1 册的书没填册号，被两人同时借出 → 也算重复借出", fails)

    # 5) 丢失：按单价赔偿、单列
    print("⑤ 丢失赔偿")
    m, _ = _mk([("B040", "丢了", "计算机", 2, 45.0)],
               [("B040", "01", "癸", D(2026, 3, 1), D(2026, 3, 31), None, 0, "丢失")])
    _assert(len(m["lost_list"]) == 1 and m["comp"] == 45.0 and m["lost"] == 1,
            "状态=丢失 → 按单价赔 45.00 元、单列，不算逾期罚金", fails)
    _assert(m["avail"] == 1, "丢失 1 册从可借里扣掉：2 册还剩 1 册可借", fails)
    _assert(m["loans"][0]["fine"] == 0.0, "丢失的册不算逾期罚金", fails)

    # 6) 可借册数扣掉在借和丢失
    print("⑥ 可借册数")
    m, _ = _mk([("B050", "三册", "财经", 3, 20.0)],
               [("B050", "01", "子", D(2026, 4, 1), D(2026, 5, 1), None),
                ("B050", "02", "丑", D(2026, 4, 1), D(2026, 4, 30), D(2026, 4, 10))])
    _assert(m["active"] == 1 and m["avail"] == 2,
            "3 册里 1 册在借、1 册已还 → 可借 2 册", fails)

    print(f"\n自检结果：{len(fails)} 项不通过" if fails else "\n自检结果：全部通过")
    return not fails


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    today = base_date(a)

    def d(n):
        return today + timedelta(days=int(n))

    # 书号, 书名, 作者, 类别, 册数, 单价, 位置
    books = [
        ("B001", "数据结构（第 2 版）", "严蔚敏", "计算机", 2, 68.0, "A 架 1 排"),
        ("B002", "会计学原理", "李海波", "财经", 2, 45.0, "B 架 2 排"),
        ("B003", "管理学", "周三多", "管理", 1, 52.0, "C 架 1 排"),
        ("B004", "Python 编程入门", "张明", "计算机", 3, 89.0, "A 架 3 排"),
        ("B005", "税法实务", "刘颖", "财经", 2, 76.0, "B 架 4 排"),
        ("B006", "中国通史", "钱穆", "历史", 1, 128.0, "D 架 2 排"),
        ("B007", "英语语法手册", "薄冰", "语言", 2, 58.0, "E 架 1 排"),
        ("B008", "经济学原理", "曼昆", "财经", 2, 98.0, "B 架 5 排"),
    ]

    # 书号, 册号, 借阅人, 借出日, 应还日, 归还日, 续借次数, 状态
    loans = [
        ("B001", "01", "陈晓", d(-50), d(-20), d(-10), 0, ""),       # 逾期 10 天 → 5 元
        ("B002", "01", "王磊", d(-50), d(-20), None, 0, ""),          # 逾期 20 天 → 10 元
        ("B003", "01", "王磊", d(-5), d(25), None, 0, ""),            # 正常在借
        ("B004", "01", "李娜", d(-60), d(-30), d(-28), 0, ""),        # 晚还 2 天 → 1 元
        ("B004", "02", "赵强", d(-30), d(0), None, 2, ""),            # 今天到期
        ("B005", "01", "孙芳", d(-45), d(-30), None, 0, ""),          # 逾期 30 天 → 15 元
        ("B005", "02", "周涛", d(-120), d(0), None, 3, ""),           # 逾期 120 天 → 封顶 20；超续借
        ("B006", "01", "吴敏", d(-40), d(-10), None, 0, "丢失"),      # 丢失 → 赔 128 元
        ("B007", "01", "郑华", d(-20), d(10), None, 1, ""),
        ("B007", "02", "陈晓", d(-150), d(-90), d(-80), 0, ""),       # 晚还 10 天 → 5 元
        ("B008", "01", "冯丽", d(-15), d(15), None, 0, ""),
        # 故意留的问题
        ("B001", "02", "何军", d(-8), d(22), None, 0, ""),
        ("B001", "02", "马超", d(-7), d(23), None, 0, ""),            # 同一册两个人同时借（重复借出）
        ("B002", "02", "林芳", d(-3), d(27), None, 0, ""),
        ("B099", "01", "杨帆", d(-10), d(20), None, 0, ""),          # 目录里没有 B099
        ("B004", "03", "陈晓", d(-9), d(-1), None, 0, "已丢"),        # 状态认不出
        ("B006", "01", "朱琳", d(-6), d(24), None, 0, ""),            # 这个书号只有 1 册，已经借给吴敏
        ("B008", "02", "秦松", d(-4), d(26), None, 0, ""),
    ]

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "图书借阅.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "图书借阅.xlsx"
    out = hk.new_path(out)

    wb = Workbook()
    ws = wb.active
    ws.title = "图书目录"
    ws["A1"] = "示例图书目录（书号、书名、人名都是编的，只用来试 check / ledger）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["书号", "书名", "作者", "类别", "册数", "单价（元）", "位置"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(books, 3):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j == 6:
                c.number_format = "#,##0.00"
    for j, w in enumerate([10, 26, 12, 10, 7, 12, 14], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C3"

    ws2 = wb.create_sheet("借阅记录")
    head2 = ["书号", "册号", "借阅人", "借出日", "应还日", "归还日", "续借次数", "状态", "备注"]
    for j, h in enumerate(head2, 1):
        c = ws2.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(loans, 2):
        for j, v in enumerate(r, 1):
            c = ws2.cell(i, j, v)
            if j in (4, 5, 6):
                c.number_format = "yyyy-mm-dd"
    for j, w in enumerate([10, 8, 10, 11, 11, 11, 9, 9, 16], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    ws2.freeze_panes = "A2"
    wb.save(str(out))

    print(f"已存：{out}（两张表：图书目录、借阅记录）")
    print(f"目录 {len(books)} 种 {sum(b[4] for b in books)} 册，借阅记录 {len(loans)} 条，故意留了这些问题：")
    print("  1. B099：目录里没有这个书号")
    print("  2. B001 02 册：何军、马超同时借出（重复借出）")
    print("  3. B006 只有 1 册，吴敏（丢失）和朱琳同时在借（超借）")
    print("  4. 周涛续借 3 次（超过 2 次上限）")
    print("  5. 吴敏：状态=丢失，按单价赔 128 元")
    print("  6. 陈晓：状态写成「已丢」，认不出")
    print("  另：陈晓 1 册晚还 10 天、李娜晚还 2 天、郑华 1 册晚还 10 天，会算历史罚金；"
          "王磊、孙芳、周涛还没还，进催还通知。")
    print("\n接着跑：check 图书借阅.xlsx　和　ledger 图书借阅.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读图书目录和借阅记录、能写借阅台账 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    print("催还通知是纯文本，只用标准库；本技能不需要 Word，也不用装别的包。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="ll.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("ledger", help="出借阅台账 Excel（6 张表）和催还通知")
    c.add_argument("file")
    c.add_argument("--loans", help="借阅记录在单独的文件里时指定它")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c.add_argument("--today", help="按哪天算（默认今天），试数据时用")
    c.add_argument("--rate", type=float, help=f"逾期每天罚多少钱（默认 {RATE:g} 元）")
    c.add_argument("--cap", type=float, help=f"单册罚金封顶（默认 {CAP:g} 元）")
    c.add_argument("--max-renew", dest="max_renew", type=int, help=f"最多续借几次（默认 {MAX_RENEW} 次）")
    c = s.add_parser("check", help="内置自检（不算你的表）；带上文件时再查这个表的数据质量")
    c.add_argument("file", nargs="?")
    c.add_argument("--loans", help="借阅记录在单独的文件里时指定它")
    c.add_argument("--today")
    c.add_argument("--rate", type=float)
    c.add_argument("--cap", type=float)
    c.add_argument("--max-renew", dest="max_renew", type=int)
    c = s.add_parser("sample", help="造一份示例目录 + 借阅记录（故意留了 6 处问题）")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    c.add_argument("--today", help="按哪天算（默认今天）")
    return hk.run(p, {"ledger": cmd_ledger, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
