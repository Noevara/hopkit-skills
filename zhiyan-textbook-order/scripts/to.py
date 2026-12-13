"""教材征订：读班级表（年级、班级、人数、班主任）和教材目录（书名、ISBN、版本/版次、出版社、
单价、适用年级、学科、配套类型），按年级班级人数算订数（学生用书=人数，教师用书=班主任数或固定
本数），汇总按年级、学科、出版社；查同年级同学科多版本、缺版本号、人数异常、ISBN 重复、教材目录
没有对应年级；出征订汇总 Excel、下单表和核对说明。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from pathlib import Path

import hk_route as hk

DEFAULT_MIN_CLASS = 10     # 一个班少于这么多人要提醒（--min-class）
DEFAULT_MAX_CLASS = 80     # 一个班多于这么多人要提醒（--max-class）
DEFAULT_TEACHER_FIXED = 1  # --teacher-mode fixed 时每个年级订几本

CN_DIGIT = {"一": 1, "二": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9, "十": 10}
CN_TEXT = "一二三四五六七八九"

KIND_ORDER = {"student": 0, "teacher": 1, "workbook": 2}
KIND_NAME = {"student": "学生用书", "teacher": "教师用书", "workbook": "练习册"}

CLASS_ALIASES = {
    "grade": ("年级", "所属年级", "使用年级", "年级名称"),
    "cls": ("班级", "班级名称", "班别", "教学班", "班级号"),
    "size": ("人数", "学生数", "班级人数", "在册人数", "学生人数", "班额", "实有人数"),
    "head": ("班主任", "班主任姓名", "班主任老师", "班主任名称"),
}
CLASS_ORDER = ["grade", "cls", "size", "head"]
CLASS_NAME = {"grade": "年级", "cls": "班级", "size": "人数", "head": "班主任"}
CLASS_BONUS = {"grade": 3, "size": 2, "cls": 2}

BOOK_ALIASES = {
    "title": ("书名", "教材名称", "教材", "图书名称", "名称"),
    "isbn": ("isbn", "书号", "isbn号", "isbn码", "国际标准书号"),
    "edition": ("版本", "版次", "版本/版次", "版本号", "版次号", "版本信息", "印刷批次"),
    "pub": ("出版社", "出版单位", "出版者"),
    "price": ("单价", "定价", "价格", "零售价", "单价元"),
    "grade": ("适用年级", "年级", "使用年级", "适用学段"),
    "subject": ("学科", "科目", "课程", "学科名称"),
    "kind": ("配套类型", "类型", "配套", "用书类型", "图书类型", "种类"),
}
BOOK_ORDER = ["title", "isbn", "edition", "pub", "price", "grade", "subject", "kind"]
BOOK_NAME = {"title": "书名", "isbn": "ISBN", "edition": "版本/版次", "pub": "出版社",
             "price": "单价", "grade": "适用年级", "subject": "学科", "kind": "配套类型"}
BOOK_BONUS = {"title": 3, "price": 2, "isbn": 2}

EXCLUDE = ("合计", "小计", "总计", "备注", "说明")

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
EXCEL_EPOCH = date(1899, 12, 30)


# ---------- 表头 ----------

def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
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
            if i in used or not h or any(t in h for t in EXCLUDE):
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


def find_header(rows, aliases, order, bonus):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, aliases, order)
        score = len(cols) + sum(w for k, w in bonus.items() if k in cols)
        if score > best[0]:
            best = (score, i, cols)
    return best[1], best[2]


def read_rows(f, aliases, order, bonus, sheet=None):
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
            _, cols = find_header(rows, aliases, order, bonus)
            score = len(cols) + sum(w for k, w in bonus.items() if k in cols)
            if best is None or score > best[0]:
                best = (score, name, rows)
        if best is None:
            raise hk.UserError("这个 Excel 是空的")
        return best[2], best[1]
    finally:
        wb.close()


# ---------- 日期和数字 ----------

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


def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "").replace(" ", "").replace("　", "")
    s = s.replace("（", "(").replace("）", ")")
    if not s or s.lower() in ("-", "—", "–", "/", "无", "n/a", "na", "待定"):
        return None
    s = s.replace("元", "").replace("册", "").replace("本", "")
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)", s)
    return float(m.group(1)) if m else None


def money(x):
    return "—" if x is None else f"{x:,.2f}"


# ---------- 年级 ----------

def parse_grades(s):
    """把「五年级」「5年级」「初一」「1-2年级」「一至六年级」认成 {5}、{7}、{1,2}、{1..6}"""
    t = str(s or "")
    t = t.translate(str.maketrans("０１２３４５６７８９", "0123456789"))
    t = t.replace("　", "").replace(" ", "")
    for a, b in (("～", "-"), ("~", "-"), ("—", "-"), ("–", "-"), ("－", "-"), ("至", "-"), ("到", "-")):
        t = t.replace(a, b)
    if not t:
        return None
    m = re.search(r"初([一二三])", t)
    if m:
        return frozenset({6 + CN_DIGIT[m.group(1)]})
    m = re.search(r"高([一二三])", t)
    if m:
        return frozenset({9 + CN_DIGIT[m.group(1)]})
    if "小学" in t:
        return frozenset(range(1, 7))
    if "初中" in t:
        return frozenset(range(7, 10))
    if "高中" in t:
        return frozenset(range(10, 13))
    t2 = "".join(str(CN_DIGIT[c]) if c in CN_DIGIT else c for c in t)
    t2 = t2.replace("年级", "").replace("级", "")
    out = set()
    for a, b in re.findall(r"(\d{1,2})\s*-\s*(\d{1,2})", t2):
        a, b = int(a), int(b)
        if 1 <= a <= b <= 12:
            out.update(range(a, b + 1))
    if out:
        return frozenset(out)
    vals = {int(n) for n in re.findall(r"\d{1,2}", t2) if 1 <= int(n) <= 12}
    return frozenset(vals) if vals else None


def gname(n):
    if n is None:
        return "（年级没填）"
    if 1 <= n <= 9:
        return CN_TEXT[n - 1] + "年级"
    return {10: "高一", 11: "高二", 12: "高三"}.get(n, f"{n}年级")


def class_no(cls):
    nums = re.findall(r"\d{1,2}", str(cls or ""))
    return int(nums[0]) if nums else 99


def kind_of(s):
    """学生用书 / 教师用书 / 练习册；返回 (类型, 备注)"""
    t = str(s or "").strip()
    if not t:
        return "student", "empty"
    if any(k in t for k in ("教师", "教参", "教师版", "老师用")):
        return "teacher", ""
    if any(k in t for k in ("练习", "作业", "习题", "同步", "配套练习")):
        return "workbook", ""
    if any(k in t for k in ("学生", "课本", "教科书", "教材")):
        return "student", ""
    return "student", "unknown"


# ---------- 解析 ----------

def parse_classes(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        cls = str(g("cls") or "").strip()
        if cls in ("合计", "小计", "总计") or cls.startswith("合计"):
            continue
        raw_grade = str(g("grade") or "").strip()
        size = to_num(g("size"))
        rec = {
            "row": i + 1,
            "grade_raw": raw_grade,
            "g": None,
            "cls": cls,
            "size": int(size) if size is not None and abs(size - round(size)) < 1e-9 else size,
            "head": str(g("head") or "").strip(),
            "bad": [],
        }
        gs = parse_grades(raw_grade)
        if gs and len(gs) == 1:
            rec["g"] = next(iter(gs))
        elif raw_grade:
            rec["bad"].append(("grade", raw_grade))
        out.append(rec)
    return out


def parse_books(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        title = str(g("title") or "").strip()
        if title in ("合计", "小计", "总计") or title.startswith("合计"):
            continue
        raw_grade = str(g("grade") or "").strip()
        kind, kind_note = kind_of(g("kind"))
        isbn = str(g("isbn") or "").strip()
        isbn = isbn[:-2] if isbn.endswith(".0") and isbn[:-2].isdigit() else isbn
        price = to_num(g("price"))
        rec = {
            "row": i + 1,
            "title": title,
            "isbn": isbn,
            "isbn_key": re.sub(r"[-\s]", "", isbn).upper(),
            "edition": str(g("edition") or "").strip(),
            "pub": str(g("pub") or "").strip(),
            "price": price,
            "grade_raw": raw_grade,
            "grades": parse_grades(raw_grade),
            "subject": str(g("subject") or "").strip(),
            "kind": kind,
            "kind_note": kind_note,
            "kind_raw": str(g("kind") or "").strip(),
        }
        rec["edition_norm"] = re.sub(r"[\s　]", "", rec["edition"])
        out.append(rec)
    return out


# ---------- 算订数 ----------

def group_key(b, g):
    return (g, b["subject"] or "（学科没填）", b["kind"])


def find_conflicts(books, class_grades):
    """同一年级 + 同一学科 + 同一配套类型出现两个及以上不同版本，算冲突。
    保留目录里先出现的那一版，其余标为未下单，等人工确认。"""
    groups = {}
    for idx, b in enumerate(books):
        if not b["grades"] or b["kind_note"] == "unknown":
            continue
        for g in b["grades"]:
            if g in class_grades:
                groups.setdefault(group_key(b, g), []).append(idx)
    conflicts, skip = [], set()
    for key, idxs in groups.items():
        eds = []
        for idx in idxs:
            ed = books[idx]["edition_norm"]
            if ed and ed not in eds:
                eds.append(ed)
        if len(eds) <= 1:
            continue
        keep_ed = eds[0]
        kept = [idx for idx in idxs if books[idx]["edition_norm"] == keep_ed][0]
        losers = [idx for idx in idxs if books[idx]["edition_norm"] != keep_ed]
        for idx in losers:
            skip.add((idx, key[0]))
        conflicts.append({
            "g": key[0], "subject": key[1], "kind": key[2],
            "keep": books[kept], "drop": [books[idx] for idx in losers],
            "editions": eds, "row": books[kept]["row"],
        })
    return conflicts, skip


def compute(classes, books, teacher_mode, teacher_fixed):
    ok_classes = [c for c in classes if c["g"] is not None and c["size"]]
    class_grades = sorted({c["g"] for c in ok_classes})
    by_grade = {g: sorted([c for c in ok_classes if c["g"] == g],
                          key=lambda c: (class_no(c["cls"]), c["cls"])) for g in class_grades}
    conflicts, skip = find_conflicts(books, set(class_grades))
    rows = []
    grade_stat = {}
    for g in class_grades:
        gl = by_grade[g]
        students = sum(int(c["size"]) for c in gl)
        heads = len({c["head"] for c in gl if c["head"]})
        tq = heads if teacher_mode == "head" else teacher_fixed
        note_t = "按班主任数" if teacher_mode == "head" else f"按固定 {teacher_fixed} 本/年级"
        if teacher_mode == "head" and heads == 0:
            note_t = "班主任没填，教师用书没订"
        grade_stat[g] = {"classes": len(gl), "students": students, "heads": heads,
                         "student_qty": 0, "teacher_qty": 0, "workbook_qty": 0,
                         "amount": 0.0, "amount_known": True, "titles": set()}
        for idx, b in enumerate(books):
            if not b["grades"] or g not in b["grades"] or b["kind_note"] == "unknown":
                continue
            if (idx, g) in skip:
                continue
            st = grade_stat[g]
            st["titles"].add(idx)
            if b["kind"] == "teacher":
                qty = tq
                amount = round(qty * b["price"], 2) if b["price"] is not None else None
                if amount is None:
                    st["amount_known"] = False
                else:
                    st["amount"] += amount
                st["teacher_qty"] += qty
                rows.append({
                    "g": g, "cls": "（全年级）", "size": None,
                    "head": f"{heads} 名班主任" if teacher_mode == "head" else "",
                    "book_idx": idx, "title": b["title"], "isbn": b["isbn"],
                    "edition": b["edition"], "pub": b["pub"], "subject": b["subject"],
                    "kind": b["kind"], "price": b["price"], "qty": qty,
                    "amount": amount, "note": note_t,
                })
            else:
                for c in gl:
                    qty = int(c["size"])
                    amount = round(qty * b["price"], 2) if b["price"] is not None else None
                    if amount is None:
                        st["amount_known"] = False
                    else:
                        st["amount"] += amount
                    if b["kind"] == "workbook":
                        st["workbook_qty"] += qty
                    else:
                        st["student_qty"] += qty
                    rows.append({
                        "g": g, "cls": c["cls"], "size": qty, "head": c["head"],
                        "book_idx": idx, "title": b["title"], "isbn": b["isbn"],
                        "edition": b["edition"], "pub": b["pub"], "subject": b["subject"],
                        "kind": b["kind"], "price": b["price"], "qty": qty,
                        "amount": amount, "note": "",
                    })
    rows.sort(key=lambda r: (r["g"], 99 if r["cls"].startswith("（") else class_no(r["cls"]),
                             KIND_ORDER.get(r["kind"], 9), r["title"]))
    return rows, grade_stat, conflicts, skip, class_grades, by_grade


def order_lines(rows):
    """按 教材 × 年级 合并，下单表用"""
    agg = {}
    for r in rows:
        k = (r["book_idx"], r["g"])
        if k not in agg:
            agg[k] = dict(r, qty=0, amount=0.0, amount_known=True)
        a = agg[k]
        a["qty"] += r["qty"]
        if r["amount"] is None:
            a["amount_known"] = False
        else:
            a["amount"] += r["amount"]
    out = [a for a in agg.values()]
    out.sort(key=lambda a: (a["pub"] or "（出版社没填）", a["g"],
                            KIND_ORDER.get(a["kind"], 9), a["title"]))
    return out


def summarize_by(rows, keyfunc):
    out = {}
    for r in rows:
        k = keyfunc(r)
        s = out.setdefault(k, {"student": 0, "teacher": 0, "workbook": 0, "amount": 0.0,
                               "known": True, "titles": set(), "grades": set()})
        s[r["kind"]] += r["qty"]
        s["titles"].add(r["book_idx"])
        s["grades"].add(r["g"])
        if r["amount"] is None:
            s["known"] = False
        else:
            s["amount"] += r["amount"]
    return out


# ---------- 检查 ----------

def validate(classes, books, class_grades, min_class, max_class):
    out = []

    def add(lv, target, row, what, fix):
        out.append((lv, target, row, what, fix))

    seen = {}
    for c in classes:
        label = c["cls"] or "（没写班级）"
        if c["g"] is None:
            add("✘", label, c["row"], f"年级认不出：{c['grade_raw'] or '空着'}",
                "年级写 一年级 / 1年级 / 初一 都行；一个班一行，别写「全年级」「小学部」")
        if not c["cls"]:
            add("✘", label, c["row"], "班级空着", "补上班级，例如 1班、五（1）班；后面按班级核对订数")
        if c["size"] is None:
            add("✘", label, c["row"], "人数空着或不是数字",
                "人数只填数字，别写「45 人左右」；一个班一行，没有这个班就删掉这一行")
        elif c["size"] <= 0:
            add("✘", label, c["row"], f"人数是 {c['size']:g}，不是正数", "填实际在册人数")
        elif c["size"] < min_class or c["size"] > max_class:
            add("⚠", label, c["row"],
                f"人数 {c['size']:g} 人，超出 {min_class}–{max_class} 的常规范围",
                "核对是不是把几个班、全年级的人数填到一个班了；确实是小班或大班，"
                "用 --min-class / --max-class 放宽，别让提醒一直响")
        if not c["head"]:
            add("⚠", label, c["row"], "班主任空着",
                "补上班主任：教师用书默认按班主任数订，空着这个班的教师用书就少一本")
        if c["g"] is not None and c["cls"]:
            seen.setdefault((c["g"], c["cls"]), []).append(c)
    for (g, cls), lst in seen.items():
        if len(lst) > 1:
            rows = "、".join(str(x["row"]) for x in lst)
            for c in lst:
                add("✘", cls, c["row"], f"{gname(g)}{cls} 重复（第 {rows} 行）",
                    "一个班只能一行：重复的合并，人数相加或改成实际人数，否则订数会翻倍")

    isbn_seen = {}
    for b in books:
        label = b["title"] or "（没写书名）"
        if not b["title"]:
            add("✘", label, b["row"], "书名空着", "补上书的全名，下单表按书名发出版社")
        if not b["edition"]:
            add("✘", label, b["row"], "缺版本号（版本/版次空着）",
                "补上「2024年6月第1版」这样的版本号：不同版次内容不一样，订错了要换货")
        if not b["grade_raw"]:
            add("✘", label, b["row"], "适用年级空着",
                "补上适用年级（一年级 / 1-2年级 / 初一）；没有适用年级就没法算订数")
        elif b["grades"] is None:
            add("✘", label, b["row"], f"适用年级认不出：{b['grade_raw']}",
                "写成 一年级、1年级、1-2年级、初一 这样；一个年级一本就写一个年级")
        if not b["isbn"]:
            add("⚠", label, b["row"], "ISBN 空着", "补上书背面的 ISBN：出版社按 ISBN 配货，没有容易发错版")
        else:
            isbn_seen.setdefault(b["isbn_key"], []).append(b)
        if not b["pub"]:
            add("⚠", label, b["row"], "出版社空着", "补上出版社：下单表按出版社分组")
        if b["price"] is None:
            add("⚠", label, b["row"], "单价空着或不是数字", "补上单价（元）；没有单价就算不出金额")
        elif b["price"] <= 0:
            add("⚠", label, b["row"], f"单价是 {b['price']:g}，不是正数", "核对定价")
        if b["kind_note"] == "unknown":
            add("⚠", label, b["row"], f"配套类型认不出：{b['kind_raw']}",
                "配套类型只能写：学生用书、教师用书、练习册；认不出的这本先不下单，改成对的再跑")
        elif b["kind_note"] == "empty":
            add("⚠", label, b["row"], "配套类型空着，按学生用书算",
                "补上 学生用书 / 教师用书 / 练习册：教师用书按班主任数订，跟学生用书不一样")
        if not b["subject"]:
            add("⚠", label, b["row"], "学科空着", "补上学科：同年级同学科多版本要靠它查")

    for key, lst in isbn_seen.items():
        if len(lst) > 1:
            rows = "、".join(str(x["row"]) for x in lst)
            names = "；".join(x["title"] for x in lst)
            for b in lst:
                add("✘", b["title"] or key, b["row"], f"ISBN「{b['isbn']}」重复（第 {rows} 行）：{names}",
                    "一本书一个 ISBN：核对书背面的号，别把练习册的号抄到课本上；重复的会重复下单")

    book_grades = set()
    for b in books:
        if b["grades"]:
            book_grades |= b["grades"]
    for g in sorted(class_grades):
        if g not in book_grades:
            add("⚠", gname(g), 0, f"教材目录里没有 {gname(g)} 的任何教材",
                f"补上 {gname(g)} 的教材；不补的话这个年级不会出现在下单表里")
    for g in sorted(book_grades - set(class_grades)):
        add("⚠", gname(g), 0, f"教材目录里的 {gname(g)} 在班级表里没有对应班级",
            "确认是给别的学校、别的校区用的，还是适用年级写错了；本校不订的可以删掉")

    groups = {}
    for b in books:
        if not b["grades"] or b["kind_note"] == "unknown":
            continue
        for g in b["grades"]:
            if g in class_grades:
                groups.setdefault(group_key(b, g), []).append(b)
    for (g, subj, kind), lst in groups.items():
        eds = []
        for b in lst:
            if b["edition_norm"] and b["edition_norm"] not in eds:
                eds.append(b["edition_norm"])
        if len(eds) > 1:
            names = "；".join(f"{b['title']}（{b['edition'] or '版本空'}，{b['pub'] or '出版社空'}）"
                             for b in lst)
            add("✘", f"{gname(g)}·{subj}", lst[0]["row"],
                f"同一学科有 {len(eds)} 个{KIND_NAME[kind]}版本：{names}",
                "同年级同学科只能用一个版本：确认用哪版，把另一版删掉或改适用年级；"
                "本工具按目录先出现的那版下单，其余的不进下单表")
    order = {"✘": 0, "⚠": 1, "·": 2}
    out.sort(key=lambda p: (order[p[0]], p[2] if p[2] else 9999))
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
    widths = [min(w, 40) for w in widths]
    print("  ".join(pad(h, widths[i]) for i, h in enumerate(head)))
    print("  ".join("-" * w for w in widths))
    for r in rows:
        print("  ".join(pad(v, widths[i], right=(i > 0 and bool(re.fullmatch(r"-?[\d,.]+", str(v)))))
                       for i, v in enumerate(r)))


# ---------- Excel ----------

def head_row(ws, head, widths, rows_start=1):
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    fill = PatternFill("solid", fgColor="DCE6F1")
    for j, h in enumerate(head, 1):
        c = ws.cell(rows_start, j, h)
        c.font = Font(bold=True)
        c.fill = fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w


def order_xlsx(out, rows, grade_stat, by_subject, by_pub, books, classes, conflicts,
               skip, teacher_mode, teacher_fixed, min_class, max_class):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    warn_fill = PatternFill("solid", fgColor="FFEB9C")
    red = PatternFill("solid", fgColor="FFC7CE")
    wb = Workbook()

    students = sum(st["students"] for st in grade_stat.values())
    classes_n = sum(st["classes"] for st in grade_stat.values())
    total_qty = sum(r["qty"] for r in rows)
    total_amount = sum(r["amount"] for r in rows if r["amount"] is not None)
    grade_n = len(grade_stat)
    titles = len({r["book_idx"] for r in rows})

    # 一、按班级明细
    ws = wb.active
    ws.title = "按班级明细"
    ws["A1"] = "教材征订汇总"
    ws["A1"].font = Font(bold=True, size=13)
    mode_txt = ("教师用书按班主任数" if teacher_mode == "head"
                else f"教师用书按每年级固定 {teacher_fixed} 本")
    lines = [
        f"{grade_n} 个年级、{classes_n} 个班、{students} 名学生；订 {titles} 种书，合计 {total_qty} 册，"
        f"金额 {money(round(total_amount, 2))} 元",
        f"口径：学生用书 = 班级人数；练习册 = 班级人数；{mode_txt}",
        "按年级汇总里的订数是各学科合计（每个学科都按人数订）；单科订数看「教材清单」那一页",
        "金额 = 订数 × 单价；单价空着的行金额也算不出来，见核对说明",
    ]
    for i, t in enumerate(lines, 2):
        ws.cell(i, 1, t)
    hrow = len(lines) + 3
    head = ["序号", "年级", "班级", "人数", "班主任", "书名", "ISBN", "版次", "出版社",
            "学科", "配套类型", "单价", "订数", "金额", "备注"]
    head_row(ws, head, [5, 9, 10, 7, 9, 38, 15, 15, 20, 8, 9, 8, 7, 10, 16], hrow)
    ws.freeze_panes = ws.cell(hrow + 1, 3)
    for r, x in enumerate(rows, hrow + 1):
        vals = [r - hrow, gname(x["g"]), x["cls"], x["size"], x["head"], x["title"], x["isbn"],
                x["edition"], x["pub"], x["subject"], KIND_NAME[x["kind"]], x["price"],
                x["qty"], x["amount"], x["note"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            if j == 12:
                c.number_format = "#,##0.00"
            elif j == 14:
                c.number_format = "#,##0.00"
            elif j in (1, 4, 13):
                c.alignment = Alignment(horizontal="center")
        if x["kind"] == "teacher":
            ws.cell(r, 11).fill = warn_fill
        if x["amount"] is None:
            ws.cell(r, 14).fill = red

    # 二、按年级汇总
    ws2 = wb.create_sheet("按年级汇总")
    ws2["A1"] = "按年级汇总"
    ws2["A1"].font = Font(bold=True, size=13)
    head = ["年级", "班级数", "学生数", "班主任数", "教材品种", "学生用书订数", "教师用书订数",
            "练习册订数", "总订数", "总金额"]
    head_row(ws2, head, [10, 8, 8, 9, 9, 13, 13, 12, 9, 12], 3)
    ws2.freeze_panes = "B4"
    r = 4
    for g in sorted(grade_stat):
        st = grade_stat[g]
        vals = [gname(g), st["classes"], st["students"], st["heads"], len(st["titles"]),
                st["student_qty"], st["teacher_qty"], st["workbook_qty"],
                st["student_qty"] + st["teacher_qty"] + st["workbook_qty"],
                round(st["amount"], 2)]
        for j, v in enumerate(vals, 1):
            c = ws2.cell(r, j, v)
            if j == 10:
                c.number_format = "#,##0.00"
            elif j > 1:
                c.alignment = Alignment(horizontal="center")
        r += 1
    vals = ["合计", classes_n, students, sum(st["heads"] for st in grade_stat.values()), titles,
            sum(st["student_qty"] for st in grade_stat.values()),
            sum(st["teacher_qty"] for st in grade_stat.values()),
            sum(st["workbook_qty"] for st in grade_stat.values()), total_qty,
            round(total_amount, 2)]
    for j, v in enumerate(vals, 1):
        c = ws2.cell(r, j, v)
        c.font = Font(bold=True)
        if j == 10:
            c.number_format = "#,##0.00"
        elif j > 1:
            c.alignment = Alignment(horizontal="center")

    # 三、按学科汇总
    ws3 = wb.create_sheet("按学科汇总")
    ws3["A1"] = "按学科汇总"
    ws3["A1"].font = Font(bold=True, size=13)
    head = ["学科", "教材品种", "学生用书订数", "教师用书订数", "练习册订数", "总订数", "总金额"]
    head_row(ws3, head, [14, 9, 13, 13, 12, 9, 12], 3)
    ws3.freeze_panes = "B4"
    r = 4
    for k in sorted(by_subject, key=lambda x: (-(by_subject[x]["student"] + by_subject[x]["teacher"]
                                               + by_subject[x]["workbook"]), x)):
        s = by_subject[k]
        vals = [k, len(s["titles"]), s["student"], s["teacher"], s["workbook"],
                s["student"] + s["teacher"] + s["workbook"], round(s["amount"], 2)]
        for j, v in enumerate(vals, 1):
            c = ws3.cell(r, j, v)
            if j == 7:
                c.number_format = "#,##0.00"
            elif j > 1:
                c.alignment = Alignment(horizontal="center")
        r += 1

    # 四、按出版社统计
    ws4 = wb.create_sheet("按出版社统计")
    ws4["A1"] = "按出版社统计"
    ws4["A1"].font = Font(bold=True, size=13)
    head = ["出版社", "教材品种", "学生用书订数", "教师用书订数", "练习册订数", "总订数",
            "总金额", "涉及年级"]
    head_row(ws4, head, [24, 9, 13, 13, 12, 9, 12, 24], 3)
    ws4.freeze_panes = "B4"
    r = 4
    for k in sorted(by_pub, key=lambda x: (-by_pub[x]["amount"], x)):
        s = by_pub[k]
        grades_txt = "、".join(gname(g) for g in sorted(s["grades"]))
        vals = [k, len(s["titles"]), s["student"], s["teacher"], s["workbook"],
                s["student"] + s["teacher"] + s["workbook"], round(s["amount"], 2), grades_txt]
        for j, v in enumerate(vals, 1):
            c = ws4.cell(r, j, v)
            if j == 7:
                c.number_format = "#,##0.00"
            elif j > 1:
                c.alignment = Alignment(horizontal="center")
        r += 1

    # 五、教材清单
    ws5 = wb.create_sheet("教材清单")
    ws5["A1"] = "教材清单（目录原样 + 对应学生数 + 实际下单订数）"
    ws5["A1"].font = Font(bold=True, size=13)
    head = ["序号", "书名", "ISBN", "版次", "出版社", "单价", "适用年级", "学科", "配套类型",
            "对应学生数", "下单订数", "问题"]
    head_row(ws5, head, [5, 40, 15, 15, 22, 8, 12, 8, 9, 10, 9, 30], 3)
    ws5.freeze_panes = "C4"
    ordered = {}
    for r0 in rows:
        ordered[r0["book_idx"]] = ordered.get(r0["book_idx"], 0) + r0["qty"]
    issue_of = {}
    for b in books:
        msgs = []
        if not b["edition"]:
            msgs.append("缺版本号")
        if b["price"] is None:
            msgs.append("缺单价")
        if b["kind_note"] == "unknown":
            msgs.append("配套类型认不出，未下单")
        for cf in conflicts:
            if any(x is b for x in cf["drop"]):
                msgs.append("多版本待确认，未下单")
        if b["grades"] and not (b["grades"] & set(grade_stat)):
            msgs.append("适用年级没有班级")
        issue_of[id(b)] = "；".join(msgs)
    for r0, b in enumerate(books, 4):
        matched = sum(st["students"] for g, st in grade_stat.items() if b["grades"] and g in b["grades"])
        kind_txt = KIND_NAME[b["kind"]]
        vals = [r0 - 3, b["title"], b["isbn"], b["edition"], b["pub"], b["price"],
                b["grade_raw"], b["subject"], kind_txt, matched, ordered.get(r0 - 4, 0),
                issue_of.get(id(b), "")]
        for j, v in enumerate(vals, 1):
            c = ws5.cell(r0, j, v)
            if j == 6:
                c.number_format = "#,##0.00"
            elif j in (1, 10, 11):
                c.alignment = Alignment(horizontal="center")
        if issue_of.get(id(b)):
            ws5.cell(r0, 12).fill = warn_fill
    wb.save(str(out))


def order_sheet_xlsx(out, lines, classes, teacher_mode, teacher_fixed):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    wb = Workbook()
    ws = wb.active
    ws.title = "下单表"
    ws["A1"] = "教材下单表（可直接发出版社）"
    ws["A1"].font = Font(bold=True, size=14)
    mode_txt = ("教师用书按班主任数" if teacher_mode == "head"
                else f"教师用书按每年级固定 {teacher_fixed} 本")
    ws["A2"] = f"按出版社分组；订数已按班级人数算好，学生用书 = 人数，练习册 = 人数，{mode_txt}。"
    ws["A2"].font = Font(size=9, color="666666")

    pubs = []
    for ln in lines:
        p = ln["pub"] or "（出版社没填）"
        if p not in pubs:
            pubs.append(p)
    r = 4
    for p in pubs:
        pl = [ln for ln in lines if (ln["pub"] or "（出版社没填）") == p]
        qty = sum(x["qty"] for x in pl)
        amt = sum(x["amount"] for x in pl if x["amount"] is not None)
        c = ws.cell(r, 1, f"出版社：{p}　{len(pl)} 个品种×年级　订数 {qty} 册　"
                          f"金额 {money(round(amt, 2))} 元")
        c.font = Font(bold=True, size=12)
        c.fill = PatternFill("solid", fgColor="E2EFDA")
        r += 1
        head = ["年级", "书名", "ISBN", "版次", "学科", "配套类型", "单价", "订数", "金额", "备注"]
        for j, h in enumerate(head, 1):
            c = ws.cell(r, j, h)
            c.font = Font(bold=True)
            c.fill = head_fill
            c.alignment = Alignment(horizontal="center")
        r += 1
        for x in pl:
            vals = [gname(x["g"]), x["title"], x["isbn"], x["edition"], x["subject"],
                    KIND_NAME[x["kind"]], x["price"], x["qty"], x["amount"],
                    x.get("note") or ("多版本待确认" if x.get("conflict") else "")]
            for j, v in enumerate(vals, 1):
                c = ws.cell(r, j, v)
                if j in (7, 9):
                    c.number_format = "#,##0.00"
                elif j in (1, 6, 8):
                    c.alignment = Alignment(horizontal="center")
            r += 1
        ws.cell(r, 1, f"{p} 小计").font = Font(bold=True)
        ws.cell(r, 8, qty).font = Font(bold=True)
        ws.cell(r, 9, round(amt, 2)).font = Font(bold=True)
        ws.cell(r, 8).alignment = Alignment(horizontal="center")
        ws.cell(r, 9).number_format = "#,##0.00"
        r += 2

    total_qty = sum(x["qty"] for x in lines)
    total_amt = sum(x["amount"] for x in lines if x["amount"] is not None)
    ws.cell(r, 1, "总计").font = Font(bold=True, size=12)
    ws.cell(r, 8, total_qty).font = Font(bold=True)
    ws.cell(r, 9, round(total_amt, 2)).font = Font(bold=True)
    ws.cell(r, 9).number_format = "#,##0.00"
    for j, w in enumerate([9, 42, 15, 16, 9, 10, 8, 8, 11, 16], 1):
        from openpyxl.utils import get_column_letter
        ws.column_dimensions[get_column_letter(j)].width = w
    wb.save(str(out))


# ---------- Markdown ----------

def note_md(out, rows, grade_stat, by_subject, by_pub, books, classes, conflicts, issues,
            teacher_mode, teacher_fixed, min_class, max_class):
    students = sum(st["students"] for st in grade_stat.values())
    classes_n = sum(st["classes"] for st in grade_stat.values())
    total_qty = sum(r["qty"] for r in rows)
    total_amount = sum(r["amount"] for r in rows if r["amount"] is not None)
    bad = [p for p in issues if p[0] == "✘"]
    warn = [p for p in issues if p[0] == "⚠"]
    teachers = sum(st["teacher_qty"] for st in grade_stat.values())
    mode_txt = ("学生用书 = 班级人数；教师用书 = 该年级班主任数；练习册 = 班级人数"
                if teacher_mode == "head" else
                f"学生用书 = 班级人数；教师用书 = 每年级固定 {teacher_fixed} 本；练习册 = 班级人数")

    L = ["# 教材征订核对说明", ""]
    L.append(f"- 年级 {len(grade_stat)} 个、班级 {classes_n} 个、学生 {students} 人")
    L.append(f"- 教材 {len(books)} 种，实际下单 {len({r['book_idx'] for r in rows})} 种；"
             f"合计 {total_qty} 册，金额 {money(round(total_amount, 2))} 元（教师用书 {teachers} 册）")
    L.append(f"- 口径：{mode_txt}；金额 = 订数 × 单价")
    L.append("- 「按年级」里的订数是各学科合计（每个学科都按人数订）；单科订数看「教材清单」，"
             "例如五年级语文学生用书 = 45 + 48 + 42 = 135 册，教师用书按班主任数 = 3 册")
    L.append(f"- 数据检查：必须改 {len(bad)} 条、留意 {len(warn)} 条；明细见第五部分")
    L.append("")
    L.append("## 一、按年级")
    L.append("")
    L.append("| 年级 | 班级数 | 学生数 | 班主任数 | 学生用书 | 教师用书 | 练习册 | 总订数 | 金额 |")
    L.append("|---|---|---|---|---|---|---|---|---|")
    for g in sorted(grade_stat):
        st = grade_stat[g]
        L.append(f"| {gname(g)} | {st['classes']} | {st['students']} | {st['heads']} | "
                 f"{st['student_qty']} | {st['teacher_qty']} | {st['workbook_qty']} | "
                 f"{st['student_qty'] + st['teacher_qty'] + st['workbook_qty']} | "
                 f"{money(round(st['amount'], 2))} |")
    L.append("")
    L.append("## 二、按学科")
    L.append("")
    L.append("| 学科 | 品种 | 学生用书 | 教师用书 | 练习册 | 总订数 | 金额 |")
    L.append("|---|---|---|---|---|---|---|")
    for k in sorted(by_subject, key=lambda x: -(by_subject[x]["student"] + by_subject[x]["teacher"]
                                               + by_subject[x]["workbook"])):
        s = by_subject[k]
        L.append(f"| {k} | {len(s['titles'])} | {s['student']} | {s['teacher']} | {s['workbook']} | "
                 f"{s['student'] + s['teacher'] + s['workbook']} | {money(round(s['amount'], 2))} |")
    L.append("")
    L.append("## 三、按出版社")
    L.append("")
    L.append("| 出版社 | 品种 | 总订数 | 金额 |")
    L.append("|---|---|---|---|")
    for k in sorted(by_pub, key=lambda x: -by_pub[x]["amount"]):
        s = by_pub[k]
        L.append(f"| {k} | {len(s['titles'])} | {s['student'] + s['teacher'] + s['workbook']} | "
                 f"{money(round(s['amount'], 2))} |")
    L.append("")
    L.append("## 四、下单前要确认的问题")
    L.append("")
    if conflicts:
        L.append("### 同学科多版本（必须先定版本）")
        L.append("")
        for cf in conflicts:
            drops = "；".join(f"{b['title']}（{b['edition'] or '版本空'}，{b['pub'] or '出版社空'}）"
                              for b in cf["drop"])
            L.append(f"- {gname(cf['g'])}·{cf['subject']}·{KIND_NAME[cf['kind']]}："
                     f"已按下单的版本是「{cf['keep']['title']}（{cf['keep']['edition'] or '版本空'}）」；"
                     f"未下单的版本：{drops}")
        L.append("")
        L.append("确认学校实际用哪一版后，把不用的那版删掉或改适用年级，再跑一遍；"
                 "那一版现在没有进下单表，金额也没有算它。")
        L.append("")
    if bad or warn:
        L.append("### 数据问题")
        L.append("")
        L.append("| 级别 | 对象 | 问题 | 怎么改 |")
        L.append("|---|---|---|---|")
        for lv, nm, rn, what, fix in bad + warn:
            L.append(f"| {lv} | {nm} | {what} | {fix} |")
        L.append("")
    else:
        L.append("没查出问题：两张表的年级、班级、人数、版本、ISBN 都对得上。")
        L.append("")
    L.append("## 五、怎么算的")
    L.append("")
    L.append("- 学生用书：每个班按本班人数订；同一年级几个班相加，就是该年级学生用书的订数。")
    L.append("- 教师用书：默认按该年级班主任人数订（一个班主任一本）；也可以改成每年级固定本数，"
             "用 `--teacher-mode fixed --teacher-fixed 1`。")
    L.append("- 练习册：跟学生用书一样，按班级人数订。")
    L.append("- 教材目录里「适用年级」可以写一个年级，也可以写 1-2年级、一至六年级，会展开成多个年级。")
    L.append("- 同一本教材的适用年级里有几个年级有班级，就按这几个年级各算一次。")
    L.append(f"- 人数 {min_class}–{max_class} 之外会提醒，是提醒核对，不是不让订；小班、大班用 "
             "`--min-class` / `--max-class` 调。")
    L.append("")
    L.append("## 六、提醒")
    L.append("")
    L.append("- 下单前把「按班级明细」的总数和班主任手里的学生名册对一遍：转学、休学的会让人数有出入。")
    L.append("- 教材版本、书号、定价以出版社当期目录为准；改版、换封面都可能换 ISBN。")
    L.append("- 教师用书一般跟学生用书同版配套订，别只订学生用书。")
    L.append("- 教师用书按班主任数只是常用口径；教研组、图书馆也要的话，在固定本数上加上去。")
    Path(out).write_text("\n".join(L) + "\n", encoding="utf-8")


# ---------- 命令 ----------

def load_classes(a):
    f = hk.need_file(a.classes, ".xlsx", ".xlsm", ".csv", ".xls")
    rows, sheet = read_rows(f, CLASS_ALIASES, CLASS_ORDER, CLASS_BONUS,
                            getattr(a, "sheet_class", None))
    hrow, cols = find_header(rows, CLASS_ALIASES, CLASS_ORDER, CLASS_BONUS)
    if hrow is None or "grade" not in cols or "size" not in cols:
        raise hk.UserError("班级表没认出「年级」和「人数」列：表头写上 年级、班级、人数、班主任，"
                           "表头放在前几行，别合并单元格")
    recs = parse_classes(rows, hrow, cols)
    if not recs:
        raise hk.UserError("班级表里一个班也没读到：检查是不是从表头下面就开始空着")
    return f, sheet, cols, recs


def load_books(a):
    f = hk.need_file(a.catalog, ".xlsx", ".xlsm", ".csv", ".xls")
    rows, sheet = read_rows(f, BOOK_ALIASES, BOOK_ORDER, BOOK_BONUS,
                            getattr(a, "sheet_book", None))
    hrow, cols = find_header(rows, BOOK_ALIASES, BOOK_ORDER, BOOK_BONUS)
    if hrow is None or "title" not in cols or "grade" not in cols:
        raise hk.UserError("教材目录没认出「书名」和「适用年级」列：表头写上 书名、ISBN、版本/版次、"
                           "出版社、单价、适用年级、学科、配套类型")
    recs = parse_books(rows, hrow, cols)
    if not recs:
        raise hk.UserError("教材目录里一本教材也没读到：检查是不是从表头下面就开始空着")
    return f, sheet, cols, recs


def settings(a):
    min_class = getattr(a, "min_class", None) or DEFAULT_MIN_CLASS
    max_class = getattr(a, "max_class", None) or DEFAULT_MAX_CLASS
    if min_class >= max_class:
        raise hk.UserError("--min-class 要小于 --max-class")
    mode = getattr(a, "teacher_mode", None) or "head"
    fixed = getattr(a, "teacher_fixed", None) or DEFAULT_TEACHER_FIXED
    return min_class, max_class, mode, fixed


def cmd_order(a):
    cf, csheet, ccols, classes = load_classes(a)
    bf, bsheet, bcols, books = load_books(a)
    min_class, max_class, mode, fixed = settings(a)
    ok_classes = [c for c in classes if c["g"] is not None and c["size"]]
    class_grades = sorted({c["g"] for c in ok_classes})
    rows, grade_stat, conflicts, skip, cg, by_grade = compute(classes, books, mode, fixed)
    lines = order_lines(rows)
    skip_conflict = {id(b) for cf in conflicts for b in cf["drop"]}
    idx_of_row = {b["row"]: i for i, b in enumerate(books)}
    conflict_idx = {idx_of_row[x["row"]] for cf in conflicts for x in cf["drop"]}
    for ln in lines:
        if ln["book_idx"] in conflict_idx:
            ln["conflict"] = True
    by_subject = summarize_by(rows, lambda r: r["subject"] or "（学科没填）")
    by_pub = summarize_by(rows, lambda r: r["pub"] or "（出版社没填）")
    issues = validate(classes, books, class_grades, min_class, max_class)

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(out_dir / "征订汇总.xlsx")
    xls2 = hk.new_path(out_dir / "下单表.xlsx")
    md = hk.new_path(out_dir / "核对说明.md")
    order_xlsx(xls, rows, grade_stat, by_subject, by_pub, books, classes, conflicts, skip,
               mode, fixed, min_class, max_class)
    order_sheet_xlsx(xls2, lines, classes, mode, fixed)
    note_md(md, rows, grade_stat, by_subject, by_pub, books, classes, conflicts, issues,
            mode, fixed, min_class, max_class)

    total_qty = sum(r["qty"] for r in rows)
    total_amount = sum(r["amount"] for r in rows if r["amount"] is not None)
    print(f"读班级表：{cf.name}（工作表「{csheet}」）　{len(classes)} 行、{len(ok_classes)} 个班")
    print(f"读教材目录：{bf.name}（工作表「{bsheet}」）　{len(books)} 种")
    print("认出的班级表列：" + "、".join(CLASS_NAME[r] for r in CLASS_ORDER if r in ccols))
    print("认出的教材目录列：" + "、".join(BOOK_NAME[r] for r in BOOK_ORDER if r in bcols))
    print(f"口径：学生用书 = 人数；练习册 = 人数；"
          + ("教师用书 = 班主任数" if mode == "head" else f"教师用书 = 每年级固定 {fixed} 本"))
    print("（按年级的学生用书订数是各学科合计；单科订数看教材清单，例如五年级语文 = 45+48+42 = 135）")
    print(f"\n一、按年级（合计 {sum(st['students'] for st in grade_stat.values())} 名学生，"
          f"{len(grade_stat)} 个年级）")
    print_table(["年级", "班数", "学生数", "班主任", "学生用书", "教师用书", "练习册", "总订数"],
                [[gname(g), st["classes"], st["students"], st["heads"], st["student_qty"],
                  st["teacher_qty"], st["workbook_qty"],
                  st["student_qty"] + st["teacher_qty"] + st["workbook_qty"]]
                 for g, st in sorted(grade_stat.items())])
    print(f"\n二、汇总：{len({r['book_idx'] for r in rows})} 种书，{total_qty} 册，"
          f"金额 {money(round(total_amount, 2))} 元")
    print("按出版社：")
    for k in sorted(by_pub, key=lambda x: -by_pub[x]["amount"]):
        s = by_pub[k]
        print(f"  {k}：{len(s['titles'])} 种、{s['student'] + s['teacher'] + s['workbook']} 册、"
              f"{money(round(s['amount'], 2))} 元")
    if conflicts:
        print(f"\n三、同学科多版本 {len(conflicts)} 组（按目录里先出现的版本下单，其余没下单，先确认）")
        for cf in conflicts:
            drops = "；".join(f"{b['title']}（{b['edition'] or '版本空'}）" for b in cf["drop"])
            print(f"  {gname(cf['g'])}·{cf['subject']}·{KIND_NAME[cf['kind']]}："
                  f"下单「{cf['keep']['title']}」，未下单 {drops}")
    else:
        print("\n三、同学科多版本：0 组")
    bad = [p for p in issues if p[0] == "✘"]
    warn = [p for p in issues if p[0] == "⚠"]
    print(f"\n数据检查：✘ {len(bad)} 条，⚠ {len(warn)} 条" + ("（先跑 check 看怎么改）" if bad else ""))

    print("\n已生成：")
    print(f"  {xls}")
    print("    5 张表：按班级明细、按年级汇总、按学科汇总、按出版社统计、教材清单")
    print(f"  {xls2}")
    print("    按出版社分块，每块一行一个小计，末尾总计，可以直接发出版社")
    print(f"  {md}")
    print("    结论、按年级/学科/出版社、下单前要确认的问题、怎么算的、提醒")
    return 0


def cmd_check(a):
    cf, csheet, ccols, classes = load_classes(a)
    bf, bsheet, bcols, books = load_books(a)
    min_class, max_class, mode, fixed = settings(a)
    class_grades = sorted({c["g"] for c in classes if c["g"] is not None and c["size"]})
    issues = validate(classes, books, class_grades, min_class, max_class)
    bad = [p for p in issues if p[0] == "✘"]
    warn = [p for p in issues if p[0] == "⚠"]
    info = [p for p in issues if p[0] == "·"]

    print(f"班级表：{cf.name}（工作表「{csheet}」）　{len(classes)} 行")
    print("认出的列：" + "、".join(CLASS_NAME[r] for r in CLASS_ORDER if r in ccols))
    print(f"教材目录：{bf.name}（工作表「{bsheet}」）　{len(books)} 种")
    print("认出的列：" + "、".join(BOOK_NAME[r] for r in BOOK_ORDER if r in bcols))
    print(f"班级表里 {len(class_grades)} 个年级有班级："
          + "、".join(gname(g) for g in class_grades))
    for role, label in (("cls", "班级"), ("head", "班主任")):
        if role not in ccols:
            print(f"  ⚠ 班级表没有「{label}」列")
    for role, label in (("isbn", "ISBN"), ("edition", "版本/版次"), ("price", "单价")):
        if role not in bcols:
            print(f"  ⚠ 教材目录没有「{label}」列")
    print()

    def dump(items_, tag, head):
        if not items_:
            print(f"{tag} {head}（0）")
            return
        print(f"{tag} {head}（{len(items_)}）")
        for i, (lv, nm, rn, what, fix) in enumerate(items_, 1):
            where = f"第 {rn} 行" if rn else "两张表之间"
            print(f"  {i}. {nm}（{where}）　{what}")
            print(f"     怎么改：{fix}")

    dump(bad, "✘", "必须改：不改的话订数或下单会出错")
    print()
    dump(warn, "⚠", "留意：数据缺口和该补的字段")
    print()
    dump(info, "·", "看情况：提醒一下，不算错")
    print(f"\n合计：班级 {len(classes)} 行、教材 {len(books)} 种，"
          f"✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
    if bad:
        print("先把 ✘ 改掉，再跑 order；人数、版本、ISBN 有问题，订出来的数不可信。")
    else:
        print("✘ 没有；可以跑 order 出征订汇总、下单表和核对说明。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out_dir = Path(a.out).expanduser() if a.out else Path.cwd()
    if out_dir.suffix.lower() == ".xlsx":
        out_dir = out_dir.parent
    out_dir.mkdir(parents=True, exist_ok=True)

    classes = [
        (1, "1班", 38, "张丽"),
        (1, "2班", 40, "王敏"),
        (2, "1班", 42, "李强"),
        (2, "2班", 44, "刘洋"),
        (3, "1班", 45, "陈静"),
        (3, "2班", 46, "赵磊"),
        (4, "1班", 41, "孙芳"),
        (4, "2班", 43, "周涛"),
        (5, "1班", 45, "吴敏"),
        (5, "2班", 48, "郑华"),
        (5, "3班", 42, "冯刚"),
        (6, "1班", 47, "陈晨"),
        (6, "2班", 39, "杨帆"),
        (6, "3班", 95, ""),
    ]

    books = []
    seq = [100000]
    price_base = {"语文": 10.5, "数学": 9.8, "英语": 12.0, "科学": 8.5}

    def add(g, subject, kind, pub, edition):
        seq[0] += 1
        suffix = {"student": "", "teacher": "（教师用书）", "workbook": ""}[kind]
        if kind == "workbook":
            title = f"义务教育教科书配套练习册·{subject}·{gname(g)}上册"
        else:
            title = f"义务教育教科书·{subject}·{gname(g)}上册{suffix}"
        base = price_base[subject] + {"student": 0, "teacher": 2.0, "workbook": -3.5}[kind]
        books.append([title, f"9787107{seq[0]:06d}", edition, pub, round(base, 2),
                      gname(g), subject, KIND_NAME[kind]])

    for g in range(1, 7):
        subs = ["语文", "数学", "英语"]
        if g >= 3:
            subs.append("科学")
        for subj in subs:
            if subj == "英语" and g == 6:
                continue  # 六年级没有英语教材：教材目录没有对应年级的例子
            add(g, subj, "student", "人民教育出版社", "2024年6月第1版")
            add(g, subj, "teacher", "人民教育出版社", "2024年6月第1版")
            if subj in ("语文", "数学"):
                add(g, subj, "workbook", "人民教育出版社", "2024年6月第1版")

    # 五年级数学多一个北师大版：同年级同学科多版本
    add(5, "数学", "student", "北京师范大学出版社", "2023年7月第2版")
    add(5, "数学", "teacher", "北京师范大学出版社", "2023年7月第2版")
    # 七年级语文：教材目录里有，班级表里没有七年级
    add(7, "语文", "student", "人民教育出版社", "2024年6月第1版")

    # 三年级英语缺版本号
    for b in books:
        if b[0].endswith("英语·三年级上册") and "教师" not in b[0] and "练习册" not in b[0]:
            b[2] = ""
    # 四年级两本书 ISBN 重复
    a4 = next(b for b in books if "科学·四年级上册" in b[0] and "教师" not in b[0])
    b4 = next(b for b in books if "数学·四年级上册" in b[0] and "练习册" in b[0])
    b4[1] = a4[1]
    # 二年级数学练习册配套类型写成「教辅」
    c2 = next(b for b in books if "练习册·数学·二年级上册" in b[0])
    c2[7] = "教辅"

    wb = Workbook()
    ws = wb.active
    ws.title = "班级表"
    ws["A1"] = "示例班级表（年级、班级、人数、班主任都是编的，只用来试 check / order）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["年级", "班级", "人数", "班主任"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, (g, cls, size, head_) in enumerate(classes, 3):
        ws.cell(i, 1, gname(g))
        ws.cell(i, 2, cls)
        ws.cell(i, 3, size)
        ws.cell(i, 4, head_)
    for j, w in enumerate([10, 10, 8, 10], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A3"
    f1 = hk.new_path(out_dir / "班级表.xlsx")
    wb.save(str(f1))

    wb2 = Workbook()
    ws2 = wb2.active
    ws2.title = "教材目录"
    ws2["A1"] = "示例教材目录（书名、ISBN、版本、单价都是编的，只用来试 check / order）"
    ws2["A1"].font = Font(bold=True, size=12)
    head = ["书名", "ISBN", "版本/版次", "出版社", "单价（元）", "适用年级", "学科", "配套类型"]
    for j, h in enumerate(head, 1):
        c = ws2.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(books, 3):
        for j, v in enumerate(row, 1):
            c = ws2.cell(i, j, v)
            if j == 5:
                c.number_format = "#,##0.00"
    for j, w in enumerate([46, 16, 16, 22, 10, 10, 8, 10], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    ws2.freeze_panes = "A3"
    f2 = hk.new_path(out_dir / "教材目录.xlsx")
    wb2.save(str(f2))

    print(f"已存：{f1}")
    print(f"已存：{f2}")
    print(f"班级表 {len(classes)} 个班（{sum(c[2] for c in classes)} 名学生），"
          f"教材目录 {len(books)} 种。故意留了 6 处问题，用来试 check：")
    print("  1. 五年级数学有两个版本：人教社和北师大社，同年级同学科多版本")
    print("  2. 三年级英语学生用书缺版本号")
    print("  3. 四年级科学学生用书和四年级数学练习册 ISBN 写成同一个")
    print("  4. 六年级 3班 95 人，超出 80 人的常规范围")
    print("  5. 六年级 3班 班主任空着")
    print("  6. 教材目录里有七年级语文，班级表里没有七年级（教材目录没有对应年级）")
    print("\n正常的：五年级 3 个班 45/48/42 人，学生用书订数 135、教师用书 3 本；"
          "\n二年级数学练习册的配套类型写成「教辅」，认不出，这本不会下单，改对再跑。")
    print("\n接着跑：check 班级表.xlsx 教材目录.xlsx　和　order 班级表.xlsx 教材目录.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读班级表和教材目录、能写征订汇总和下单表 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    print("核对说明 Markdown 是手写的，只用标准库，不需要额外装包。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    # 开发态下 hk_route 是从 ../_common 导入的，按它自己的位置找不到 references/routes.json；
    # 指回本技能目录，打包后这里和 scripts/ 同级，值不变。
    hk.ROOT = Path(__file__).resolve().parent.parent
    p = argparse.ArgumentParser(prog="to.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    def common(c):
        c.add_argument("classes", help="班级表")
        c.add_argument("catalog", help="教材目录")
        c.add_argument("--sheet-class", help="班级表用哪张工作表")
        c.add_argument("--sheet-book", help="教材目录用哪张工作表")
        c.add_argument("--teacher-mode", choices=("head", "fixed"), default="head",
                       help="教师用书怎么订：head=按班主任数（默认），fixed=每年级固定本数")
        c.add_argument("--teacher-fixed", type=int, default=DEFAULT_TEACHER_FIXED,
                       help="--teacher-mode fixed 时每个年级订几本（默认 1）")
        c.add_argument("--min-class", type=int, default=DEFAULT_MIN_CLASS,
                       help=f"人数低于多少提醒（默认 {DEFAULT_MIN_CLASS}）")
        c.add_argument("--max-class", type=int, default=DEFAULT_MAX_CLASS,
                       help=f"人数高于多少提醒（默认 {DEFAULT_MAX_CLASS}）")

    c = s.add_parser("order", help="出征订汇总 Excel、下单表和核对说明")
    common(c)
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("check", help="查两张表：人数、年级、版本、ISBN、多版本、缺年级")
    common(c)
    c = s.add_parser("sample", help="造示例班级表和教材目录，故意留 6 处问题")
    c.add_argument("--out", help="存到哪个目录")
    return hk.run(p, {"order": cmd_order, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
