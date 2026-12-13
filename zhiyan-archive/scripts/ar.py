"""文档归档·编档号·目录索引·保管期限：读文件清单（文件名、类别、年度、密级、负责人、形成日期、页数），
先校验取值和重复，再按「全宗号-年度-类别代码-保管期限代码-件号」编档号，件号按年度+类别顺编、
已有件号接着编；按类别给默认保管期限（合同 30 年、财务凭证 30 年、年度总结永久、一般行政 10 年）
并可覆盖；出归档目录 Excel、归档说明 Word 和到期提醒 .ics。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import hashlib
import io
import re
import sys
import unicodedata
from collections import Counter
from datetime import date, datetime, timedelta, timezone
from pathlib import Path

import hk_route as hk

DEFAULT_FONDS = "QY01"
TITLE_LINE = "文档归档·编档号·目录索引·保管期限"

LEVELS = ("公开", "内部", "秘密")
LEVEL_DEFAULT = "内部"

# 类别代码表：代码、名称；件号按「年度 + 类别」分组
CATS = [("HT", "合同"), ("CW", "财务"), ("RS", "人事"), ("XM", "项目"), ("XZ", "行政"), ("QT", "其他")]
CAT_ORDER = [c for c, _ in CATS]
CAT_ALIASES = {
    "HT": ["合同", "合同类", "合同档案", "协议", "ht"],
    "CW": ["财务", "财务类", "财务凭证", "会计", "会计档案", "账务", "cw"],
    "RS": ["人事", "人事类", "人事档案", "人力", "人力资源", "劳动", "rs"],
    "XM": ["项目", "项目类", "项目档案", "工程", "工程档案", "xm"],
    "XZ": ["行政", "行政类", "一般行政", "行政管理", "综合", "文书", "办公", "xz"],
    "QT": ["其他", "其他类", "其它", "杂项", "qt"],
}

TERMS = ("永久", "30 年", "10 年")
TERM_CODE = {"永久": "YJ", "30 年": "30", "10 年": "10"}
DEFAULT_TERM = {"HT": "30 年", "CW": "30 年", "RS": "30 年", "XM": "30 年", "XZ": "10 年", "QT": "10 年"}
# 题名关键词先于类别默认：年度总结、章程、决议、纪要 → 永久；凭证账簿报表 → 30 年；合同协议 → 30 年
TITLE_TERM = [
    (("年度总结", "工作总结", "年度报告", "年报", "大事记", "年鉴", "章程", "决议", "会议纪要"), "永久"),
    (("凭证", "账簿", "账册", "财务报表", "预算", "决算", "发票", "纳税", "审计报告"), "30 年"),
    (("合同", "协议"), "30 年"),
]

ALIASES = {
    "title": ["文件名", "文件名称", "文件题名", "题名", "标题", "文件标题", "材料名称", "名称", "文件", "材料"],
    "cat": ["类别", "档案类别", "文件类别", "类别代码", "分类", "类目"],
    "year": ["年度", "年份", "归档年度", "所属年度", "档案年度"],
    "level": ["密级", "保密级别", "保密等级", "密别", "涉密等级"],
    "owner": ["负责人", "责任人", "经办人", "归档人", "立卷人", "责任人姓名"],
    "date": ["形成日期", "成文日期", "文件日期", "落款日期", "签发日期", "形成时间", "日期"],
    "pages": ["页数", "总页数", "件内页数", "页码数", "张数", "页"],
    "term": ["保管期限", "保存期限", "保管期", "期限"],
    "no": ["档号", "档案号", "归档号"],
    "orig": ["原件号", "原档号", "旧档号", "收文号", "发文号", "文号", "原编号", "原号"],
    "place": ["存放位置", "存放地点", "库房位置", "存放处", "位置", "柜号"],
    "memo": ["备注", "说明", "备注说明", "注"],
}
ROLE_ORDER = ["title", "cat", "year", "level", "owner", "date", "pages", "term", "no", "orig", "place", "memo"]
ROLE_NAME = {"title": "文件名", "cat": "类别", "year": "年度", "level": "密级", "owner": "负责人",
             "date": "形成日期", "pages": "页数", "term": "保管期限", "no": "档号", "orig": "原件号",
             "place": "存放位置", "memo": "备注"}
DISPLAY = [r for r in ROLE_ORDER if r not in ("memo", "no")]

NO_RE = re.compile(r"^([A-Za-z0-9]{2,10})-(\d{4})-([A-Za-z]{2,4})-([A-Za-z0-9]{2})-(\d{1,5})$")


# ---------- 通用小工具 ----------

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


def norm(v):
    return str("" if v is None else v).replace("　", " ").strip()


def fmt_n(x):
    return "—" if x is None else f"{x:,}"


# ---------- 类别表 ----------

def build_cats(extra=None):
    cats = {c: {"name": n, "aliases": list(CAT_ALIASES.get(c, []))} for c, n in CATS}
    for item in extra or []:
        for part in str(item).replace("，", ",").split(","):
            part = part.strip()
            if not part:
                continue
            if "=" not in part:
                raise hk.UserError(f"--cat 要写成「代码=名称」，如 --cat FL=法律；收到「{part}」")
            code, name = part.split("=", 1)
            code, name = code.strip().upper(), name.strip()
            if not re.fullmatch(r"[A-Z]{2,4}", code):
                raise hk.UserError(f"类别代码只能用 2–4 个英文字母，如 HT、FL；收到「{code}」")
            if not name:
                raise hk.UserError(f"类别「{code}」后面要写中文名，如 --cat {code}=法律")
            if code not in cats:
                cats[code] = {"name": name, "aliases": []}
            cats[code]["name"] = name
            for a in (name, name + "类", code.lower()):
                if a not in cats[code]["aliases"]:
                    cats[code]["aliases"].append(a)
    return cats


def cat_name(cats, code):
    return (cats.get(code) or {}).get("name", code or "—")


def cat_order(cats, code):
    return CAT_ORDER.index(code) if code in CAT_ORDER else len(CAT_ORDER)


def resolve_cat(raw, cats):
    s = norm(raw)
    if not s:
        return None
    key = s.upper().replace(" ", "")
    if key in cats:
        return key
    for cand in (s, s.replace(" ", ""), re.sub(r"(档案|文件|类)$", "", s)):
        if not cand:
            continue
        for code, info in cats.items():
            if cand == info["name"] or cand.lower() in info["aliases"]:
                return code
    return None


# ---------- 取值解析 ----------

def parse_year(v):
    """返回 (年份, 出错时的原值)"""
    if v is None or isinstance(v, bool):
        return None, ""
    if isinstance(v, (int, float)):
        x = float(v)
        if x.is_integer() and 1900 <= int(x) <= 2100:
            return int(x), ""
        return None, norm(v)
    s = norm(v)
    s2 = re.sub(r"(年度|年)$", "", s.replace(" ", "")).strip()
    if re.fullmatch(r"(19|20)\d{2}", s2):
        return int(s2), ""
    if re.fullmatch(r"(19|20)\d{2}\.0+", s2):
        return int(float(s2)), ""
    return None, s


def parse_date(v):
    """返回 (日期, 是不是只写了年月)"""
    if v is None or isinstance(v, bool):
        return None, False
    if isinstance(v, datetime):
        return v.date(), False
    if isinstance(v, date):
        return v, False
    if isinstance(v, (int, float)):
        x = float(v)
        if not x.is_integer():
            return None, False
        x = int(x)
        if 19000101 <= x <= 21001231:
            s = str(x)
            try:
                return date(int(s[:4]), int(s[4:6]), int(s[6:])), False
            except ValueError:
                return None, False
        if 20000 <= x <= 60000:
            try:
                from openpyxl.utils.datetime import from_excel
                return from_excel(x).date(), False
            except Exception:  # noqa: BLE001
                return None, False
        if 1900 <= x <= 2100:
            return date(x, 1, 1), True
        return None, False
    s = norm(v).replace("．", ".").replace("／", "/").replace("－", "-").replace("—", "-")
    if not s:
        return None, False
    m = re.fullmatch(r"((?:19|20)\d{2})\s*[-/.年]\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})\s*日?", s)
    if m:
        try:
            return date(int(m.group(1)), int(m.group(2)), int(m.group(3))), False
        except ValueError:
            return None, False
    m = re.fullmatch(r"((?:19|20)\d{2})(\d{2})(\d{2})", s)
    if m:
        try:
            return date(int(m.group(1)), int(m.group(2)), int(m.group(3))), False
        except ValueError:
            return None, False
    m = re.fullmatch(r"((?:19|20)\d{2})\s*[-/.年]\s*(\d{1,2})\s*月?", s)
    if m and 1 <= int(m.group(2)) <= 12:
        return date(int(m.group(1)), int(m.group(2)), 1), True
    return None, False


def parse_pages(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        x = float(v)
        return int(x) if x.is_integer() and x >= 1 else None
    s = norm(v).replace(",", "").replace("，", "")
    s = re.sub(r"(页|张|面)$", "", s).strip()
    if re.fullmatch(r"\d+", s) and int(s) >= 1:
        return int(s)
    return None


def norm_level(v):
    """返回 (密级, 标记)；标记 None 正常，blank 没填，other 不在三档里"""
    s = norm(v).replace("级", "").replace(" ", "")
    if not s:
        return LEVEL_DEFAULT, "blank"
    if s in LEVELS:
        return s, None
    return s, "other"


def norm_term(v):
    """返回 (期限, 标记)；标记 None 正常，blank 没填，old 旧口径，bad 认不出"""
    s = norm(v).replace(" ", "").replace("　", "")
    if not s:
        return None, "blank"
    if s in ("永久", "永久保存", "永久保管", "永久档案"):
        return "永久", None
    if s in ("30年", "三十年", "30", "30年保存", "30年保管"):
        return "30 年", None
    if s in ("10年", "十年", "10", "10年保存", "10年保管"):
        return "10 年", None
    if s in ("长期", "长期保存", "长期保管"):
        return "30 年", "old"
    return None, "bad"


def default_term(cat, title):
    t = norm(title)
    for kws, term in TITLE_TERM:
        if any(k in t for k in kws):
            return term, next((k for k in kws if k in t), "")
    return DEFAULT_TERM.get(cat, "10 年"), ""


def parse_no(v):
    s = norm(v).replace(" ", "").upper()
    if not s:
        return None
    m = NO_RE.match(s)
    if not m:
        return None
    return {"fonds": m.group(1), "year": int(m.group(2)), "cat": m.group(3),
            "term": m.group(4), "piece": int(m.group(5))}


def add_years(d, n):
    try:
        return d.replace(year=d.year + n)
    except ValueError:
        return d.replace(year=d.year + n, day=28)


def years_of(term):
    return {"10 年": 10, "30 年": 30}.get(term)


# ---------- 读表 ----------

def norm_head(h):
    s = str(h if h is not None else "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def detect_columns(headers):
    hs = [norm_head(h) for h in headers]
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
    """找表头：至少要认出 2 列，免得把只有一列的标题行当成表头"""
    best = (0, None, {})
    for i, r in enumerate(rows[:12]):
        cols = detect_columns(r)
        score = (len(cols) + 2 * ("title" in cols) + ("date" in cols) + ("cat" in cols)
                 + ("year" in cols))
        if score > best[0]:
            best = (score, i, cols)
    if best[1] is None or len(best[2]) < 2:
        return None, {}
    return best[1], best[2]


def read_rows(f, sheet=None):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet；Excel 才需要指定表名")
        text = hk.read_text(f)
        head = text[:4000]
        delim = "\t" if head.count("\t") > head.count(",") else ","
        return [list(r) for r in csv.reader(io.StringIO(text), delimiter=delim)], "CSV"
    if suffix == ".xls":
        raise hk.UserError("老的 .xls 打不开：先用 Excel 或 WPS 打开，另存为 .xlsx 再跑")
    if suffix not in (".xlsx", ".xlsm"):
        raise hk.UserError("只认 .xlsx、.xlsm、.csv；纸质目录的照片、扫描件先用识别表格的技能转成 Excel")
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
            ws = wb[name]
            rows = [list(r) for r in ws.iter_rows(values_only=True)]
            if len(rows) > 20000:
                rows = rows[:20000]
            if not rows:
                continue
            hrow, cols = find_header(rows)
            score = len(cols) + 3 * ("title" in cols) + ("year" in cols) + ("date" in cols)
            if best is None or score > best[0]:
                best = (score, name, rows)
        if best is None:
            raise hk.UserError("这个 Excel 是空的")
        return best[2], best[1]
    finally:
        wb.close()


def parse_rows(rows, hrow, cols, cats):
    recs = []
    for idx in range(hrow + 1, len(rows)):
        r = rows[idx] or []
        if all(c is None or str(c).strip() == "" for c in r):
            continue
        first = norm(r[0]) if r else ""
        if re.match(r"^(合\s*计|总\s*计|小\s*计|以下空白)", first):
            continue

        def cell(role):
            i = cols.get(role)
            return r[i] if (i is not None and i < len(r)) else None

        if all(cell(x) is None or norm(cell(x)) == "" for x in DISPLAY):
            continue
        rec = {"row": idx + 1, "raw": {k: norm(cell(k)) for k in ROLE_ORDER}}
        rec["title"] = rec["raw"]["title"]
        rec["owner"] = rec["raw"]["owner"]
        rec["memo"] = rec["raw"]["memo"]
        rec["place"] = rec["raw"]["place"]

        d, partial = parse_date(cell("date"))
        y, yerr = parse_year(cell("year"))
        rec["date"], rec["date_partial"], rec["date_err"] = d, partial, rec["raw"]["date"]
        if y is None and d is not None and not rec["raw"]["year"]:
            rec["year"], rec["year_err"], rec["year_derived"] = d.year, "", True
        else:
            rec["year"], rec["year_err"], rec["year_derived"] = y, yerr, False
        rec["cat_raw"] = rec["raw"]["cat"]
        rec["cat"] = resolve_cat(cell("cat"), cats)
        rec["pages"] = parse_pages(cell("pages"))
        rec["pages_raw"] = rec["raw"]["pages"]

        lv, lflag = norm_level(cell("level"))
        rec["level"], rec["level_flag"] = lv, lflag
        tr, tflag = norm_term(cell("term")) if "term" in cols else (None, "blank")
        rec["term_given"], rec["term_flag"] = tr, tflag
        if tr:
            rec["term"], rec["term_src"] = tr, "given"
        elif tflag == "blank":
            rec["term_src"] = "default"
            rec["term"] = None if rec["cat"] is None else default_term(rec["cat"], rec["title"])[0]
        else:
            rec["term"], rec["term_src"] = None, "given"

        rec["no_raw"] = rec["raw"]["no"]
        rec["no_parsed"] = parse_no(rec["no_raw"])
        rec["orig"] = rec["raw"]["orig"]
        rec["piece"] = None
        rec["auto"] = []
        recs.append(rec)
    return recs


# ---------- 校验 ----------

def collect_issues(recs, cats, fonds):
    """返回 [(级别, 行号, 题名, 负责人, 问题, 怎么改, 标签)]"""
    issues = []
    for rec in recs:
        rn, t, own = rec["row"], rec["title"] or "（未填文件名）", rec["owner"]
        who = f"，负责人 {own}" if own else ""

        if not rec["title"]:
            issues.append(("✘", rn, t, own, "文件名为空", "补上文件名，后面要和原件核对", "title"))
        if rec["year"] is None:
            issues.append(("✘", rn, t, own,
                           f"年度「{rec['year_err'] or '空'}」不是 4 位年份"
                           + ("，形成日期也认不出" if rec["date"] is None else ""),
                           "年度写成 2025、2026 这样的 4 位数字；只有「26」的补成 2026", "year"))
        elif rec["date"] is not None and rec["year"] != rec["date"].year:
            issues.append(("⚠", rn, t, own,
                           f"年度 {rec['year']} 和形成日期 {rec['date']:%Y-%m-%d} 不在同一年",
                           "跨年归档的文件按形成年度归；确实是上年形成、今年归档的，备注里写清楚", "year"))
        if rec["cat"] is None:
            issues.append(("✘", rn, t, own,
                           f"类别「{rec['cat_raw'] or '空'}」没登记",
                           "改成表里的类别名或代码（" + "、".join(f"{c} {i['name']}" for c, i in cats.items())
                           + "）；要新增类别，加参数 --cat FL=法律", "cat"))
        if rec["date"] is None:
            issues.append(("✘", rn, t, own, f"形成日期「{rec['date_err'] or '空'}」认不出",
                           "写成 2025-03-05 或 2025年3月5日；只写年月的按当月 1 日算", "date"))
        if rec["term"] is None:
            if rec["term_flag"] == "bad":
                msg = f"保管期限「{rec['raw'].get('term') or '空'}」认不出"
                fix = "只填 永久 / 30 年 / 10 年三种；旧口径的「长期」按 30 年算"
                issues.append(("✘", rn, t, own, msg, fix, "term"))
            elif rec["cat"] is not None:
                issues.append(("✘", rn, t, own, "保管期限空着",
                               "按类别默认值填（合同 30 年、财务凭证 30 年、年度总结永久、一般行政 10 年）",
                               "term"))
        if rec["pages"] is None:
            msg = (f"页数「{rec['pages_raw']}」不是正整数" if rec["pages_raw"] else "页数没填") + who
            issues.append(("⚠", rn, t, own, msg,
                           "数一下原件（含附件）的总页数；暂时不知道就先填大致页数，备注写「页数待核」", "pages"))
        if rec["level_flag"] == "blank":
            issues.append(("⚠", rn, t, own, f"密级没填{who}，编档时按「内部」记",
                           "按保密规定标 公开 / 内部 / 秘密；定不了就写「内部」并在备注注明待定", "level"))
        elif rec["level_flag"] == "other":
            issues.append(("⚠", rn, t, own,
                           f"密级「{rec['level']}」不在 公开 / 内部 / 秘密 三档里",
                           "本表按三档编目，按原样保留了；请档案室和保密岗确认后再定", "level"))
        if rec["term_src"] == "given" and rec["term_flag"] == "old":
            issues.append(("⚠", rn, t, own, f"保管期限写的是「{rec['raw'].get('term')}」（旧口径）",
                           "新标准只有 永久 / 30 年 / 10 年，「长期」这里先按 30 年算，请核实", "term"))
        if rec["cat"] and rec["term_src"] == "default" and rec["term"]:
            dflt, kw = default_term(rec["cat"], rec["title"])
            if kw and dflt != DEFAULT_TERM.get(rec["cat"], "10 年"):
                issues.append(("·", rn, t, own,
                               f"题名里有「{kw}」，期限按 {dflt} 定（类别默认 {DEFAULT_TERM.get(rec['cat'], '—')}）",
                               "有异议就在「保管期限」列直接写，写了的优先", "term"))

    # 年度是推导出来的
    derived = [r for r in recs if r.get("year_derived")]
    if derived:
        issues.append(("·", 0, "", "",
                       f"{len(derived)} 行没填年度，按形成日期取了年份",
                       "想固定归档年度就在「年度」列补上", "year"))
    # 只有年月
    part = [r for r in recs if r["date_partial"]]
    if part:
        issues.append(("·", 0, "", "", f"{len(part)} 行形成日期只写了年月，按当月 1 日算",
                       "要精确到日就补上日；到期提醒按这个日期推", "date"))

    # 重复登记
    key_full = {}
    dup_pairs = set()
    for rec in recs:
        if not rec["title"]:
            continue
        k = (rec["title"], rec["year"], rec["date"], rec["pages"])
        if k in key_full:
            a = key_full[k]
            dup_pairs.add((a["row"], rec["row"]))
            issues.append(("⚠", rec["row"], rec["title"], rec["owner"],
                           f"和第 {a['row']} 行完全一样（同名、同年、同日期、同页数），像是同一件登记了两遍",
                           "确认是同一件就删掉一行；是不同版本（如原件和复印件）就在备注里分开写", "dup"))
        else:
            key_full[k] = rec
    # 同名同年度（不算完全重复）
    by_name = {}
    for rec in recs:
        if not rec["title"]:
            continue
        by_name.setdefault((rec["title"], rec["year"]), []).append(rec)
    for (title, year), group in by_name.items():
        if len(group) < 2:
            continue
        rows = sorted(r["row"] for r in group)
        if any((rows[i], rows[i + 1]) in dup_pairs or (rows[i + 1], rows[i]) in dup_pairs
               for i in range(len(rows) - 1)):
            continue
        issues.append(("⚠", rows[1], title, "",
                       f"同名同年度共 {len(group)} 条（第 {'、'.join(str(x) for x in rows)} 行）",
                       "确认是补充件、不同版本还是重复登记；不同版本的题名或备注要能区分开", "dup"))

    # 档号冲突
    issues += check_numbers(recs, fonds, cats)
    order = {"✘": 0, "⚠": 1, "·": 2}
    return sorted(issues, key=lambda i: (order.get(i[0], 9), i[1]))


def check_numbers(recs, fonds, cats):
    out = []
    seen = {}
    for rec in recs:
        p = rec["no_parsed"]
        if not p:
            continue
        key = (p["year"], p["cat"], p["piece"])
        if p["fonds"] != fonds:
            out.append(("⚠", rec["row"], rec["title"], rec["owner"],
                        f"档号里的全宗号 {p['fonds']} 和这次用的 {fonds} 不一样",
                        f"同一全宗的档案用一个全宗号；这次按 {fonds} 重编，原号记到原件号列", "no"))
        if rec["year"] is not None and p["year"] != rec["year"]:
            out.append(("✘", rec["row"], rec["title"], rec["owner"],
                        f"档号里的年度 {p['year']} 和年度列 {rec['year']} 不一致",
                        "档号按年度列重编；确认哪边对，改完再跑 check", "no"))
        elif rec["cat"] and p["cat"] != rec["cat"]:
            out.append(("✘", rec["row"], rec["title"], rec["owner"],
                        f"档号里的类别代码 {p['cat']} 和类别「{cat_name(cats, rec['cat'])}」不一致",
                        "档号按类别列重编；要么改类别，要么改档号", "no"))
        if key in seen:
            first = seen[key]
            nxt = suggested_piece(recs, p["year"], p["cat"])
            sug = f"{fonds}-{p['year']}-{p['cat']}-{p['term']}-{nxt:04d}"
            out.append(("⚠", rec["row"], rec["title"], rec["owner"],
                        f"档号 {rec['no_raw']} 和第 {first['row']} 行重复",
                        f"同一档号不能给两件用；建议这件改成 {sug}。直接跑 number 也行，会自动改号并在备注写明", "no"))
            rec["suggest_no"] = sug
        else:
            seen[key] = rec
    return out


def suggested_piece(recs, year, cat):
    used = [r["no_parsed"]["piece"] for r in recs
            if r["no_parsed"] and r["no_parsed"]["year"] == year and r["no_parsed"]["cat"] == cat]
    return (max(used) if used else 0) + 1


# ---------- 编号 ----------

def assign_numbers(recs, fonds, cats):
    groups = {}
    for rec in recs:
        groups.setdefault((rec["year"], rec["cat"]), []).append(rec)

    kept = new = 0
    for (year, cat), group in groups.items():
        taken = set()
        for rec in group:                       # 先认已经有的件号，按行的先后
            p = rec["no_parsed"]
            ok = (p and rec["year"] is not None and p["year"] == year and p["cat"] == cat
                  and p["piece"] not in taken)
            if ok:
                rec["piece"] = p["piece"]
                taken.add(p["piece"])
                rec["kept"] = True
            else:
                if p and p["year"] == year and p["cat"] == cat:
                    rec["auto"].append("原档号重复，已改号")
                rec["piece"] = None
                rec["kept"] = False
        nxt = (max(taken) if taken else 0) + 1
        for rec in sorted(group, key=lambda r: (r["date"], r["row"])):   # 新号按形成日期顺编
            if rec["piece"] is not None:
                continue
            while nxt in taken:
                nxt += 1
            rec["piece"] = nxt
            taken.add(nxt)
            nxt += 1
    kept = sum(1 for r in recs if r.get("kept"))
    new = len(recs) - kept

    for rec in recs:
        rec["no"] = (f"{fonds}-{rec['year']}-{rec['cat']}-{TERM_CODE[rec['term']]}-{rec['piece']:04d}")
        if rec.get("kept"):
            rec["auto"].append(f"沿用原件号 {rec['piece']:04d}")
        elif not rec["orig"] and rec["no_raw"] and not rec["no_parsed"]:
            rec["orig"] = rec["no_raw"]
            rec["auto"].append("原档号格式不认，记到原件号")
        elif rec["no_parsed"] and not rec["orig"]:
            rec["orig"] = rec["no_raw"]
    recs.sort(key=lambda r: (r["year"], cat_order(cats, r["cat"]), r["piece"]))
    return kept, new


def auto_notes(rec):
    notes = list(rec["auto"])
    if rec["pages"] is None:
        notes.append("页数待补")
    if rec["level_flag"] in ("blank", "other"):
        notes.append("密级待定")
    return notes


def memo_of(rec):
    parts = []
    if rec["memo"]:
        parts.append(rec["memo"])
    parts += [n for n in auto_notes(rec) if n and n not in rec["memo"]]
    return "；".join(dict.fromkeys(parts))


# ---------- 统计 ----------

def summarize(recs, cats):
    s = {}
    s["n"] = len(recs)
    s["pages"] = sum(r["pages"] or 0 for r in recs)
    s["by_year"] = Counter(r["year"] for r in recs)
    s["pages_year"] = Counter()
    for r in recs:
        s["pages_year"][r["year"]] += r["pages"] or 0
    s["by_cat"] = Counter(r["cat"] for r in recs)
    s["pages_cat"] = Counter()
    for r in recs:
        s["pages_cat"][r["cat"]] += r["pages"] or 0
    s["by_term"] = Counter(r["term"] for r in recs)
    s["by_level"] = Counter(r["level"] for r in recs)
    s["cross"] = {}
    for r in recs:
        s["cross"][(r["cat"], r["term"])] = s["cross"].get((r["cat"], r["term"]), 0) + 1
    s["years"] = sorted(s["by_year"])
    return s


def dues(recs):
    out = []
    for r in recs:
        n = years_of(r["term"])
        if n and r["date"]:
            out.append((add_years(r["date"], n), n, r))
    return sorted(out, key=lambda x: (x[0], x[2]["no"]))


def due_of(rec):
    n = years_of(rec["term"])
    if not n or not rec["date"]:
        return None
    return add_years(rec["date"], n)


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


def write_docx(out, recs, cats, fonds, issues, source, kept, newn):
    s = summarize(recs, cats)
    d = Doc()
    ys = s["years"] or [0]
    span = f"{ys[0]}–{ys[-1]} 年" if len(ys) > 1 else f"{ys[0]} 年"
    d.p("归档说明", 20, "黑体", True, center=True, after=2)
    d.p(f"全宗 {fonds}　｜　{span}　｜　{s['n']} 件　｜　共 {s['pages']:,} 页　｜　来源：{source}",
        9.5, color=(110, 110, 110), center=True, after=10)

    # 一、编档规则
    d.h("一、编档规则")
    d.p(f"档号按「全宗号-年度-类别代码-保管期限代码-件号」组成，本批全宗号 {fonds}，例如 "
        f"{fonds}-{ys[-1]}-HT-30-0001。")
    d.p(f"· 年度：取文件的形成年度，跨年形成的按开始办理的那一年。")
    d.p(f"· 件号：在同一个「年度 + 类别」里从 0001 起顺序编，四位数字；已有件号的接着最大号往下编，"
        f"不重复、不重号（本批沿用原号 {kept} 件，新编 {newn} 件）。")
    d.p("· 类别代码和默认保管期限：")
    rows = []
    for code, info in cats.items():
        rows.append([code, info["name"], DEFAULT_TERM.get(code, "10 年"),
                     str(s["by_cat"].get(code, 0))])
    if not rows:
        rows = [["—", "—", "—", "0"]]
    d.table(["代码", "类别", "默认保管期限", "本批件数"], rows, [3.0, 4.0, 5.0, 4.2])
    d.p("· 保管期限代码：永久 YJ、30 年 30、10 年 10，写在档号第四段。")
    d.p("· 原件号：纸质原件上原有的编号（收发文号、旧档号）。本批没有编号的留空，由档案室按纸质件补。")

    # 二、归档统计
    d.h("二、归档统计")
    avg = (s["pages"] / s["n"]) if s["n"] else 0
    ytxt = "、".join(f"{y} 年 {s['by_year'][y]} 件" for y in ys)
    d.p(f"本批共归档 {s['n']} 件、{s['pages']:,} 页，平均每件 {avg:.1f} 页；按年度分：{ytxt}。")
    d.p("2.1 按类别", 11, "黑体", True, before=4)
    rows = []
    for code in sorted(s["by_cat"], key=lambda c: cat_order(cats, c)):
        rows.append([f"{cat_name(cats, code)}（{code}）", str(s["by_cat"][code]),
                     f"{s['pages_cat'][code]:,}", f"{s['by_cat'][code] / s['n'] * 100:.0f}%"])
    if not rows:
        rows = [["—", "0", "0", "—"]]
    rows.append(["合计", str(s["n"]), f"{s['pages']:,}", "100%"])
    d.table(["类别", "件数", "页数", "占比"], rows, [6.0, 3.2, 3.6, 3.4])
    d.p("2.2 按保管期限", 11, "黑体", True, before=4)
    rows = []
    for term in TERMS:
        c = s["by_term"].get(term, 0)
        rows.append([term, TERM_CODE[term], str(c), f"{c / s['n'] * 100:.0f}%" if s["n"] else "—"])
    d.table(["期限", "代码", "件数", "占比"], rows, [4.0, 3.0, 3.6, 3.4])
    d.p("2.3 按密级", 11, "黑体", True, before=4)
    rows = [[lv, str(c), f"{c / s['n'] * 100:.0f}%" if s["n"] else "—"]
            for lv, c in sorted(s["by_level"].items(), key=lambda x: -x[1])]
    d.table(["密级", "件数", "占比"], rows or [["—", "0", "—"]], [5.0, 4.0, 4.0])
    if s["by_level"].get("秘密"):
        d.hint("标「秘密」的件请按保密规定单独存放、单独登记借阅，不要和公开件混在一个盒里。")

    # 三、按类别和期限分布
    d.h("三、按类别和期限分布")
    rows = []
    for code in sorted(s["by_cat"], key=lambda c: cat_order(cats, c)):
        r = [f"{cat_name(cats, code)}（{code}）"]
        tot = 0
        for term in TERMS:
            c = s["cross"].get((code, term), 0)
            r.append(str(c) if c else "—")
            tot += c
        r.append(str(tot))
        rows.append(r)
    rows.append(["合计"] + [f"{sum(s['cross'].get((c, t), 0) for c in s['by_cat'])}" for t in TERMS]
                + [str(s["n"])])
    d.table(["类别", "永久", "30 年", "10 年", "合计"], rows, [6.2, 2.5, 2.5, 2.5, 2.5])
    d.p("期限先按题名关键词定（年度总结、工作总结、年度报告、章程、决议、会议纪要记永久；凭证、账簿、"
        "财务报表、预算决算、发票记 30 年；合同、协议记 30 年），没有关键词再按类别默认值。"
        "清单里「保管期限」列写了什么就以什么为准。", 10)
    d.hint("这张表就是排架和分盒的依据：同一类别、同一期限的件放一起，盒脊上写类别和起止件号。")

    # 四、待补材料清单
    d.h("四、待补材料清单")
    todo = [i for i in issues if i[0] != "✘" and i[6] in ("pages", "level", "dup", "date", "year")]
    if todo:
        rows = []
        for n, (lv, row, title, owner, msg, fix, tag) in enumerate(todo, 1):
            if owner:
                msg = msg.replace(f"，负责人 {owner}", "")
            rows.append([str(n), f"第 {row} 行" if row else "整张表", title or "—", owner or "—",
                         msg, fix])
        d.table(["#", "位置", "题名", "负责人", "缺什么", "怎么补"], rows, [0.9, 1.9, 4.2, 2.0, 4.2, 3.0],
                size=8.5)
    else:
        d.p("这一批没有待补项：页数、日期、密级都齐，也没有查出重复登记。")
    no_orig = sum(1 for r in recs if not r["orig"])
    if no_orig:
        d.p(f"另：{no_orig} 件的「原件号」空着。原件号是纸质件上的收发文号或旧档号，"
            f"要和纸质原件对一遍再补，不影响档号和排架。", 10)
    term_tips = [i for i in issues if i[0] == "·" and i[6] == "term"]
    if term_tips:
        d.p(f"期限提示：{len(term_tips)} 件的期限是按题名关键词定的（年度总结、决议、会议纪要记永久，"
            f"凭证账簿报表记 30 年），有异议在清单「保管期限」列直接写，写了的优先。", 10)
    n_dup = sum(1 for r in recs if any("重复" in x for x in r["auto"]))
    if n_dup:
        d.p(f"有 {n_dup} 件原档号和别的件撞了，已按顺序改号，原号记在原件号列。", 10)

    # 五、保管期限与到期
    d.h("五、保管期限与到期提醒")
    dl = dues(recs)
    d.p(f"到期日按「形成日期 + 期限年限」算：10 年期的 {s['by_term'].get('10 年', 0)} 件、"
        f"30 年期的 {s['by_term'].get('30 年', 0)} 件，永久保存的 {s['by_term'].get('永久', 0)} 件不进提醒。"
        f"按档案实务，保管期限从形成年度的次年 1 月 1 日起算，所以到期提醒落在到期年度内，"
        f"建议提前 3 个月组织鉴定，决定续存还是销毁。")
    if dl:
        soon = dl[:8]
        rows = [[f"{due:%Y-%m-%d}", r["no"], r["title"][:24], r["term"]] for due, n, r in soon]
        d.table(["到期日", "档号", "题名", "期限"], rows, [3.2, 5.4, 5.4, 2.2], size=9)
        later = [x for x in dl if x[0].year > dl[0][0].year]
        if later:
            d.hint(f"最早到期的是 {dl[0][0]:%Y-%m-%d}，最晚 {dl[-1][0]:%Y-%m-%d}；"
                   f"完整清单见同目录的「到期提醒.ics」，导入日历即可提前提醒。")
    d.hint("注：销毁要按《档案法》和本单位档案管理制度走鉴定、审批、监销，不能到期直接删。")

    # 六、口径
    d.h("六、口径和需要注意的")
    d.p("· 档号、件数、页数全部按清单里的数编，缺的没补、没有猜。")
    d.p("· 类别代码、全宗号按本单位档案分类方案定；换单位用 --fonds 和 --cat 改，别手改表。")
    d.p("· 密级以保密岗的认定为准，本表只按 公开 / 内部 / 秘密 三档登记。")
    d.p("· 电子件的文件名建议和档号一致（如 QY01-2026-HT-30-0001 关于……的合同.pdf），便于以后检索。")
    d.save(out)


# ---------- Excel ----------

def write_xlsx(out, recs, cats, fonds):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    s = summarize(recs, cats)
    head_fill = PatternFill("solid", fgColor="DCE6F1")
    thin = Side(style="thin", color="B7C6DA")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    wb = Workbook()
    ws = wb.active
    ws.title = "归档目录"
    head = ["档号", "原件号", "题名", "年度", "类别", "期限", "密级", "页数", "存放位置", "备注"]
    widths = [26, 14, 46, 8, 10, 8, 8, 7, 18, 28]
    for j, (h, w) in enumerate(zip(head, widths), 1):
        c = ws.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border
        ws.column_dimensions[get_column_letter(j)].width = w
    for i, rec in enumerate(recs, 2):
        vals = [rec["no"], rec["orig"], rec["title"], rec["year"], cat_name(cats, rec["cat"]),
                rec["term"], rec["level"], rec["pages"], rec["place"], memo_of(rec)]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            c.border = border
            c.alignment = Alignment(vertical="center",
                                    horizontal="center" if j in (4, 5, 6, 7, 8) else "left",
                                    wrap_text=(j in (3, 10)))
        ws.row_dimensions[i].height = 22 if len(rec["title"]) > 24 else 18
    ws.freeze_panes = "A2"
    if recs:
        ws.auto_filter.ref = f"A1:J{len(recs) + 1}"

    ws2 = wb.create_sheet("归档统计")
    ws2["A1"] = f"全宗 {fonds}　共 {s['n']} 件　{s['pages']:,} 页"
    ws2["A1"].font = Font(bold=True, size=12)
    for j, h in enumerate(["类别", "代码", "件数", "页数", "永久", "30 年", "10 年"], 1):
        c = ws2.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    r = 4
    for code in sorted(s["by_cat"], key=lambda c: cat_order(cats, c)):
        ws2.cell(r, 1, cat_name(cats, code))
        ws2.cell(r, 2, code)
        ws2.cell(r, 3, s["by_cat"][code])
        ws2.cell(r, 4, s["pages_cat"][code])
        for k, term in enumerate(TERMS, 5):
            c = s["cross"].get((code, term), 0)
            ws2.cell(r, k, c if c else None)
        r += 1
    ws2.cell(r, 1, "合计").font = Font(bold=True)
    ws2.cell(r, 3, s["n"])
    ws2.cell(r, 4, s["pages"])
    for k, term in enumerate(TERMS, 5):
        ws2.cell(r, k, sum(s["cross"].get((c, term), 0) for c in s["by_cat"]))
    for j, w in enumerate([16, 8, 8, 10, 8, 8, 8], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    r += 2
    ws2.cell(r, 1, "按年度")
    r += 1
    for y in s["years"]:
        ws2.cell(r, 1, y)
        ws2.cell(r, 2, s["by_year"][y])
        ws2.cell(r, 3, s["pages_year"][y])
        r += 1
    r += 1
    ws2.cell(r, 1, "按密级")
    r += 1
    for lv, c in sorted(s["by_level"].items(), key=lambda x: -x[1]):
        ws2.cell(r, 1, lv)
        ws2.cell(r, 2, c)
        r += 1
    wb.save(str(out))


# ---------- 日历 ----------

def ics_esc(s):
    return (str(s or "").replace("\\", "\\\\").replace(";", "\\;")
            .replace(",", "\\,").replace("\r", "").replace("\n", "\\n"))


def ics_fold(line, limit=75):
    out, cur, curlen = [], "", 0
    for ch in line:
        n = len(ch.encode("utf-8"))
        if curlen + n > limit:
            out.append(cur)
            cur, curlen = " ", 1
        cur += ch
        curlen += n
    out.append(cur)
    return "\r\n".join(out)


def write_ics(out, recs, cats):
    stamp = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    lines = ["BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//Hopkit//zhiyan-archive 1.0//CN",
             "CALSCALE:GREGORIAN", "METHOD:PUBLISH", "X-WR-CALNAME:档案到期提醒"]
    n = 0
    for due, years, rec in dues(recs):
        uid = hashlib.sha1(f"{rec['no']}|{due.isoformat()}".encode("utf-8")).hexdigest()[:24]
        desc = "\n".join([
            f"档号：{rec['no']}",
            f"类别：{cat_name(cats, rec['cat'])}（{rec['cat']}）　期限：{rec['term']}",
            f"形成日期：{rec['date']:%Y-%m-%d}　到期日：{due:%Y-%m-%d}（{years} 年期）",
            f"页数：{rec['pages'] if rec['pages'] else '待补'}　负责人：{rec['owner'] or '待定'}",
            "处理：到期前 3 个月组织鉴定，按档案管理制度办理续存或销毁，不能到期直接删。",
        ])
        lines += [
            "BEGIN:VEVENT",
            f"UID:{uid}@hopkit-archive",
            f"DTSTAMP:{stamp}",
            f"DTSTART;VALUE=DATE:{due:%Y%m%d}",
            f"DTEND;VALUE=DATE:{due + timedelta(days=1):%Y%m%d}",
            f"SUMMARY:{ics_esc('档案到期：' + rec['title'][:40])}",
            f"DESCRIPTION:{ics_esc(desc)}",
            "CATEGORIES:文档归档",
            "TRANSP:TRANSPARENT",
            "BEGIN:VALARM",
            "TRIGGER:-P90D",
            "ACTION:DISPLAY",
            f"DESCRIPTION:{ics_esc('档案还有 90 天到期：' + rec['no'])}",
            "END:VALARM",
            "END:VEVENT",
        ]
        n += 1
    lines.append("END:VCALENDAR")
    text = "\r\n".join(ics_fold(x) for x in lines) + "\r\n"
    with open(out, "w", encoding="utf-8", newline="") as fh:
        fh.write(text)
    return n


# ---------- 命令 ----------

def load(f, sheet, cats):
    rows, sheetname = read_rows(f, sheet)
    hrow, cols = find_header(rows)
    if hrow is None or not cols:
        raise hk.UserError("没找到表头：最上面一行写列名——文件名、类别、年度、密级、负责人、形成日期、页数")
    if "title" not in cols:
        heads = "、".join(str(h) for h in (rows[hrow] or []) if norm(h))[:120]
        raise hk.UserError(f"没认出「文件名」列。表头是：{heads}。把文件名那列的表头改成「文件名」再跑")
    recs = parse_rows(rows, hrow, cols, cats)
    if not recs:
        raise hk.UserError("表里没有数据行：表头下面一行一件文件，至少填文件名")
    return recs, sheetname, hrow, rows[hrow], cols


def show_issues(issues, nok=False):
    order = {"✘": 0, "⚠": 1, "·": 2}
    for lv in ("✘", "⚠", "·"):
        group = [i for i in issues if i[0] == lv]
        if not group:
            continue
        head = {"✘": "必须先改", "⚠": "留意", "·": "提示"}[lv]
        print(f"\n{lv} {len(group)} 条（{head}）")
        for _, row, title, owner, msg, fix, tag in group:
            where = f"第 {row} 行" if row else "整张表"
            who = f"（{title}）" if title else ""
            print(f"  {where}{who}：{msg}")
            print(f"      怎么改：{fix}")
    cnt = Counter(i[0] for i in issues)
    if not issues:
        print("✔ 没查出问题，可以直接 number。")
    else:
        print(f"\n共 {len(issues)} 条：✘ {cnt.get('✘', 0)} 条必须先改，⚠ {cnt.get('⚠', 0)} 条留意，"
              f"· {cnt.get('·', 0)} 条提示。")
        if cnt.get("✘") and not nok:
            print("✘ 的改完再跑 number。")


def cmd_check(a):
    cats = build_cats(a.cat)
    f = hk.need_file(a.file)
    recs, sheet, hrow, headers, cols = load(f, a.sheet, cats)
    issues = collect_issues(recs, cats, a.fonds)
    print(f"检查：{f.name}（sheet：{sheet}，表头第 {hrow + 1} 行，数据 {len(recs)} 行）")
    print("认出：" + "　".join(f"{ROLE_NAME[r]}={headers[cols[r]]}" for r in DISPLAY if r in cols))
    print("类别：" + "、".join(f"{c} {i['name']}" for c, i in cats.items()) + f"　全宗号：{a.fonds}")
    show_issues(issues)
    return 0


def cmd_number(a):
    cats = build_cats(a.cat)
    f = hk.need_file(a.file)
    if not re.fullmatch(r"[A-Za-z0-9]{2,10}", a.fonds or ""):
        raise hk.UserError("全宗号只能用字母和数字，2–10 位，如 QY01")
    fonds = a.fonds.upper()
    recs, sheet, hrow, headers, cols = load(f, a.sheet, cats)
    issues = collect_issues(recs, cats, fonds)
    fatal = [i for i in issues if i[0] == "✘"]
    if fatal:
        print(f"这一批有 {len(fatal)} 条必须先改，还没编档号：")
        for _, row, title, owner, msg, fix, tag in fatal[:8]:
            where = f"第 {row} 行" if row else "整张表"
            print(f"  ✘ {where}（{title or '—'}）：{msg} → {fix}")
        if len(fatal) > 8:
            print(f"  …… 还有 {len(fatal) - 8} 条，跑 check 看全。")
        raise hk.UserError(f"先跑 check {f.name} 把上面这些改掉，再编档号")
    kept, newn = assign_numbers(recs, fonds, cats)
    s = summarize(recs, cats)

    print(f"读到：{f.name}（sheet：{sheet}，表头第 {hrow + 1} 行，{len(recs)} 行）")
    print("认出：" + "　".join(f"{ROLE_NAME[r]}={headers[cols[r]]}" for r in DISPLAY if r in cols))
    print(f"全宗号：{fonds}　类别：" + "、".join(f"{c} {i['name']}" for c, i in cats.items()))
    print(f"编档：{s['n']} 件、{s['pages']:,} 页（沿用原号 {kept} 件，新编 {newn} 件）\n")

    print("按年度")
    print_table(["年度", "件数", "页数"], [[str(y), str(s["by_year"][y]), f"{s['pages_year'][y]:,}"]
                                           for y in s["years"]])
    print("\n按类别")
    print_table(["类别", "代码", "件数", "页数"],
                [[cat_name(cats, c), c, str(s["by_cat"][c]), f"{s['pages_cat'][c]:,}"]
                 for c in sorted(s["by_cat"], key=lambda x: cat_order(cats, x))])
    print("\n按期限　" + "　".join(f"{t} {s['by_term'].get(t, 0)} 件" for t in TERMS))
    print("前几件（完整目录看 Excel）：")
    for rec in recs[:5]:
        print(f"  {rec['no']}　{rec['title'][:30]}")

    warn = [i for i in issues if i[0] != "✘"]
    if warn:
        print(f"\n⚠ 另有 {len(warn)} 条提示（待补、重复、期限依据），已写进归档说明第四部分，不影响编号。")

    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xlsx_out = hk.new_path(outdir / "归档目录.xlsx")
    docx_out = hk.new_path(outdir / "归档说明.docx")
    ics_out = hk.new_path(outdir / "到期提醒.ics")
    write_xlsx(xlsx_out, recs, cats, fonds)
    write_docx(docx_out, recs, cats, fonds, issues, f"{f.name}（sheet：{sheet}）", kept, newn)
    n_ics = write_ics(ics_out, recs, cats)

    print("\n已出：")
    print(f"  {xlsx_out}")
    print(f"  {docx_out}")
    print(f"  {ics_out}（{n_ics} 条到期提醒，永久保存的 {s['by_term'].get('永久', 0)} 件不进日历）")
    print("\n下一步：把「待补材料清单」发给对应的负责人补页数和密级；要汇报、上会，把归档说明交给 hopkit-report-ppt。")
    return 0


SAMPLE = [
    ("2025 年度经营工作总结", "行政", 2025, "公开", "王立", "2025-12-28", 18),
    ("2025 年度财务决算说明", "财务凭证", 2025, "内部", "陈静", "2025-12-25", 32),
    ("2025 年度财务报表（四表）", "财务凭证", 2025, "秘密", "陈静", "2025-12-20", 14),
    ("与华远物流有限公司运输服务补充协议", "合同", 2025, "内部", "李强", "2025-11-18", 9),
    ("办公设备采购合同", "合同", 2025, "公开", "王立", "2025-09-02", 26),
    ("一号厂房租赁合同", "合同", 2025, "内部", "李强", "2025-08-11", 34),
    ("2025 年三季度行政办公用品领用台账", "行政", 2025, "公开", "赵敏", "2025-10-08", 6),
    ("员工入职登记表（2025 年批次）", "人事", 2025, "内部", "孙悦", "2025-12-15", 58),
    ("2025 年度员工培训计划", "人事", 2025, "内部", "孙悦", "2025-02-10", 12),
    ("薪酬调整审批单（2025 年 7 月）", "人事", 2025, "秘密", "孙悦", "2025-07-31", 5),
    ("智能仓储改造项目可行性研究报告", "项目", 2025, "内部", "周涛", "2025-04-22", 88),
    ("智能仓储改造项目验收资料", "项目", 2025, "内部", "周涛", "2025-11-06", 126),
    ("2025 年安全生产检查记录", "行政", 2025, "公开", "赵敏", "2025-06-30", 41),
    ("2025 年度董事会决议汇编", "行政", 2025, "秘密", "王立", "2025-12-30", 22),
    ("客户投诉处理记录（2025 年）", "行政", 2025, "内部", "赵敏", "2025-12-05", 33),
    ("采购付款凭证（2025 年 10 月）", "财务凭证", 2025, "内部", "陈静", "2025-11-02", 96),
    ("银行对账单（2025 年 1–6 月）", "财务凭证", 2025, "秘密", "陈静", "2025-07-10", 62),
    ("员工花名册（2025 年末）", "人事", 2025, "秘密", "孙悦", "2025-12-31", 24),
    ("2026 年度经营计划（草案）", "行政", 2025, "内部", "王立", "2025-12-18", 45),
    ("供应商准入评估表（2025 年）", "其他", 2025, "内部", "李强", "2025-09-25", 17),
    ("商标注册证复印件", "其他", 2025, "公开", "王立", "2025-03-14", 4),
    ("2025 年党建活动记录", "行政", 2025, "", "赵敏", "2025-12-08", 19),
    ("办公设备采购合同", "合同", 2025, "公开", "王立", "2025-10-20", 24),
    ("2025 年三季度行政办公用品领用台账", "行政", 2025, "公开", "赵敏", "2025-10-08", 6),
    ("与远洋科技股份有限公司技术服务合同", "合同", 2026, "内部", "李强", "2026-01-15", 42),
    ("办公用品年度框架采购协议", "合同", 2026, "公开", "王立", "2026-02-03", 15),
    ("2026 年一季度财务报表", "财务凭证", 2026, "秘密", "陈静", "2026-04-08", 16),
    ("2026 年 3 月记账凭证", "财务凭证", 2026, "内部", "陈静", "2026-04-02", 128),
    ("2026 年度员工招聘计划", "人事", 2026, "内部", "孙悦", "2026-01-20", 11),
    ("员工离职交接单（2026 年 1–6 月）", "人事", 2026, "内部", "孙悦", "2026-07-05", 37),
    ("2026 年度安全生产责任书", "人事", 2026, "内部", "孙悦", "2026-01-28", 12),
    ("华东区域仓配一体化项目立项批复", "项目", 2026, "内部", "周涛", "2026-03-11", 9),
    ("华东区域仓配一体化项目施工图（第一批）", "项目", 2026, "秘密", "周涛", "2026-05-19", 210),
    ("2026 年端午节慰问品发放表", "行政", 2026, "公开", "赵敏", "2026-06-12", None),
    ("2026 年度上半年工作总结", "行政", 2026, "内部", "王立", "2026-07-10", 20),
    ("2026 年度工作会议纪要", "行政", 2026, "内部", "王立", "2026-02-26", 14),
    ("门禁系统运维记录（2026 年 1–6 月）", "行政", 2026, "公开", "赵敏", "2026-07-01", 6),
    ("客户满意度调查报告（2026 年）", "行政", 2026, "内部", "赵敏", "2026-09-15", 28),
    ("2026 年 5 月银行回单", "财务凭证", 2026, "内部", "陈静", "2026-06-03", 74),
    ("2026 年度企业所得税预缴申报表", "财务凭证", 2026, "秘密", "陈静", "2026-07-15", 8),
    ("设备维保服务协议（2026 年）", "合同", 2026, "内部", "李强", "2026-04-21", 23),
    ("办公家具采购合同（2026 年）", "合同", 2026, "公开", "王立", "2026-08-06", 19),
    ("档案数字化加工外包合同", "合同", 2026, "秘密", "李强", "2026-09-02", 31),
    ("2026 年消防演练记录", "其他", 2026, "公开", "赵敏", "2026-10-16", 13),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "文件清单.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "文件清单"
    ws["A1"] = "示例单位 2025–2026 年待归档文件清单（文件名是编的，只用来试 check / number）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["文件名", "类别", "年度", "密级", "负责人", "形成日期", "页数"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(SAMPLE, 3):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            if j == 3:
                c.number_format = "0"
            if j == 7:
                c.number_format = "#,##0"
    for j, w in enumerate([46, 11, 8, 8, 10, 13, 8], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A3"
    wb.save(str(out))
    print(f"已存：{out}（{len(SAMPLE)} 行）")
    print("这份示例故意留了几处小问题，用来试 check 能不能找出来：")
    print("  · 有两行完全一样（行政办公用品领用台账，2025-10-08，6 页）——同一件登记了两遍")
    print("  · 「办公设备采购合同」2025 年有两条，页数和日期都不同——同名同年度，要分版本")
    print("  · 「2025 年党建活动记录」密级空着——按内部记，会进待补清单")
    print("  · 「2026 年端午节慰问品发放表」页数空着——进待补清单")
    print("\n接着跑：check 文件清单.xlsx　然后　number 文件清单.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读文件清单、能写归档目录")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '?')}：能写归档说明")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    print(f"档号：全宗号-年度-类别代码-保管期限代码-件号，默认全宗号 {DEFAULT_FONDS}，例如 {DEFAULT_FONDS}-2026-HT-30-0001")
    print("类别：" + "、".join(f"{c} {n}" for c, n in CATS))
    print("期限：" + "、".join(TERMS) + "；默认 合同/财务/人事/项目 30 年、行政/其他 10 年，题名带「工作总结」「决议」「纪要」的记永久")
    print("这个技能在本机运行：不联网、不用 Key、不上传清单，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="ar.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    def add_common(c, with_file=True):
        if with_file:
            c.add_argument("file", help="文件清单（.xlsx、.xlsm 或 .csv，表头自动识别）")
        c.add_argument("--sheet", help="Excel 里第几张表")
        c.add_argument("--fonds", default=DEFAULT_FONDS, help=f"全宗号，默认 {DEFAULT_FONDS}")
        c.add_argument("--cat", action="append", metavar="代码=名称",
                       help="新增类别，如 FL=法律；可写多个，也可用逗号分隔")
        c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录，同名不覆盖）")

    c = s.add_parser("check", help="校验取值和重复：年度、类别、期限、日期、页数、同名、重复登记、档号冲突")
    add_common(c)
    c = s.add_parser("number", help="编档号，出归档目录 Excel、归档说明 Word 和到期提醒 ics")
    add_common(c)
    c = s.add_parser("sample", help="造一份 44 行的示例文件清单")
    c.add_argument("--out")
    return hk.run(p, {"check": cmd_check, "number": cmd_number, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
