"""工牌门禁卡台账：读人员名单（工号、姓名、部门、状态）和卡台账（卡号、工号、姓名、发放日、类型、
押金、状态、补办次数、回收日），算每人持卡情况、在职未发卡、一人多卡、离职未回收、押金在押和应退
未退、补办押金，按部门和卡类型汇总发放量；出卡台账 Excel（明细、按部门、按类型、未回收清单、
押金结算、异常清单）。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

REISSUE_DEPOSIT = 20.0      # 每次补办收多少押金，元

EXCEL_EPOCH = date(1899, 12, 30)
DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)

# ---------- 表头 ----------

PEOPLE_ALIASES = {
    "no": ("工号", "员工编号", "职工号", "人员编号", "编号"),
    "name": ("姓名", "员工姓名", "名字"),
    "dept": ("部门", "所属部门", "部门名称", "科室", "车间"),
    "status": ("人员状态", "在职状态", "状态", "是否在职"),
    "job": ("岗位", "职位", "工种"),
    "hire": ("入职日", "入职日期", "到岗日"),
}
PEOPLE_ORDER = ["no", "name", "dept", "status", "job", "hire"]

CARD_ALIASES = {
    "card": ("卡号", "卡编号", "卡片编号", "门禁卡号", "工牌号", "卡序号"),
    "no": ("工号", "员工编号", "职工号", "人员编号"),
    "name": ("姓名", "员工姓名"),
    "dept": ("部门", "所属部门"),
    "date": ("发放日", "发放日期", "发卡日期", "领卡日", "制卡日"),
    "type": ("卡类型", "卡片类型", "工牌类型", "类型"),
    "deposit": ("押金", "押金金额", "卡押金"),
    "status": ("卡状态", "卡片状态", "使用状态", "状态"),
    "reissue": ("补办次数", "重办次数", "补办"),
    "return": ("回收日", "回收日期", "退卡日", "交回日", "归还日"),
    "note": ("备注", "说明"),
}
CARD_ORDER = ["card", "no", "name", "dept", "date", "type", "deposit", "status",
              "reissue", "return", "note"]

KIND_ALIASES = {"people": PEOPLE_ALIASES, "card": CARD_ALIASES}
KIND_ORDER = {"people": PEOPLE_ORDER, "card": CARD_ORDER}
KIND_NAME = {"people": "人员名单", "card": "卡台账"}
KIND_W = {
    "people": {"no": 4, "dept": 3, "status": 2, "name": 2, "job": 1},
    "card": {"card": 5, "no": 3, "date": 3, "status": 2, "deposit": 2, "reissue": 2},
}

ROLE_NAME = {
    "people": {"no": "工号", "name": "姓名", "dept": "部门", "status": "状态",
               "job": "岗位", "hire": "入职日"},
    "card": {"card": "卡号", "no": "工号", "name": "姓名", "dept": "部门", "date": "发放日",
             "type": "类型", "deposit": "押金", "status": "卡状态", "reissue": "补办次数",
             "return": "回收日", "note": "备注"},
}

LEFT_W = ("离职", "退职", "辞退", "解除", "已走", "离岗")
ACTIVE_W = ("在职", "在岗", "正式", "试用", "实习", "正常", "在编")

RETURNED_W = ("已回收", "已退", "退回", "交回", "已交", "退还", "注销", "销卡")
LOST_W = ("丢失", "遗失", "挂失")
VOID_W = ("作废", "报废", "损坏", "失效")
INUSE_W = ("在用", "正常", "使用中", "持有", "有效", "已发")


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


def find_header(rows, aliases, order):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, aliases, order)
        sc = len(cols) + (3 if "card" in cols or "no" in cols else 0)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2]


def kind_ok(kind, cols):
    if kind == "people":
        return "no" in cols and ("dept" in cols or "name" in cols) and "card" not in cols
    return "card" in cols and ("no" in cols or "name" in cols)


def kind_score(kind, cols):
    w = KIND_W[kind]
    return sum(w.get(r, 0) for r in cols) + 0.5 * len(cols)


def read_sheets(f, sheet=None):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet；Excel 才需要指定表名")
        text = hk.read_text(f)
        head = text[:4000]
        delim = "\t" if head.count("\t") > head.count(",") else ","
        import csv
        import io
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


def pick_kinds(sheets, want):
    """每种表挑一个最像的工作表，一张表只给一种用"""
    best, used, cands = {}, set(), {}
    for kind in ("people", "card"):
        if kind not in want:
            continue
        lst = []
        for name, rows in sheets:
            hrow, cols = find_header(rows, KIND_ALIASES[kind], KIND_ORDER[kind])
            if hrow is None or not kind_ok(kind, cols):
                continue
            lst.append((kind_score(kind, cols), name, rows, hrow, cols))
        lst.sort(key=lambda x: -x[0])
        cands[kind] = lst
    for kind in ("card", "people"):
        for sc, name, rows, hrow, cols in cands.get(kind, []):
            if name in used:
                continue
            best[kind] = (name, rows, hrow, cols)
            used.add(name)
            break
    return best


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


def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "").replace("￥", "").replace("¥", "")
    s = s.replace("（", "(").replace("）", ")").replace("%", "").replace(" ", "").replace("　", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--", "待定"):
        return None
    for u in ("元", "张", "次", "个"):
        s = s.replace(u, "")
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)", s)
    if not m:
        return None
    x = float(m.group(1))
    return -x if neg else x


def q2(x):
    return float(Decimal(str(x)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def money(x):
    return "—" if x is None else f"{x:,.2f}"


def fmt_d(d):
    return "" if d is None else d.isoformat()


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
        print("  ".join(pad(v, widths[i], right=(i > 0 and bool(re.fullmatch(r"-?[\d,.%]+", str(v)))))
                       for i, v in enumerate(r)))


# ---------- 解析 ----------

def parse_people(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        no = str(g("no") or "").strip()
        if no in ("合计", "小计", "总计"):
            continue
        p = {"row": i + 1, "no": no, "name": str(g("name") or "").strip(),
             "dept": str(g("dept") or "").strip(), "job": str(g("job") or "").strip(),
             "status_raw": str(g("status") or "").strip(), "bad": []}
        p["kind"] = person_kind(p["status_raw"])
        v = g("hire")
        p["hire"] = parse_date(v)
        raw = str(v if v is not None else "").strip()
        if raw and p["hire"] is None:
            p["bad"].append(("hire", raw))
        out.append(p)
    return out


def parse_cards(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        card = str(g("card") or "").strip()
        if card in ("合计", "小计", "总计"):
            continue
        c = {"row": i + 1, "card": card, "no": str(g("no") or "").strip(),
             "name": str(g("name") or "").strip(), "dept": str(g("dept") or "").strip(),
             "type": str(g("type") or "").strip(), "status_raw": str(g("status") or "").strip(),
             "note": str(g("note") or "").strip(), "bad": []}
        for role in ("date", "return"):
            v = g(role)
            c[role] = parse_date(v)
            raw = str(v if v is not None else "").strip()
            if raw and c[role] is None:
                c["bad"].append((role, raw))
        c["deposit"] = to_num(g("deposit"))
        c["deposit_raw"] = str(g("deposit") or "").strip()
        c["reissue"] = to_num(g("reissue"))
        c["kind"] = card_kind(c["status_raw"], c["return"])
        c["flags"] = []
        out.append(c)
    return out


def person_kind(txt):
    t = norm(txt)
    if not t:
        return "active"
    if any(w in t for w in LEFT_W):
        return "left"
    if any(w in t for w in ACTIVE_W):
        return "active"
    return "?"


def card_kind(txt, ret):
    t = norm(txt)
    if any(w in t for w in RETURNED_W):
        return "returned"
    if any(w in t for w in LOST_W):
        return "lost"
    if any(w in t for w in VOID_W):
        return "void"
    if any(w in t for w in INUSE_W):
        return "inuse"
    if ret is not None:
        return "returned"
    return "inuse" if not t else "?"


HELD = ("inuse", "lost")


# ---------- 计算 ----------

def compute(people, cards, opts, base):
    probs = []

    def add(lv, who, row, what, fix, amt=None):
        probs.append((lv, who, row, what, fix, amt))

    # ---- 人员 ----
    ppl, seen_no = [], {}
    for p in people:
        for role, raw in p["bad"]:
            add("⚠", p["no"] or p["name"], p["row"], f"入职日「{raw}」认不出",
                "改成 2024-03-01 这样（或 Excel 日期格式）；入职日只做参考，不影响发放和押金", None)
        if not p["no"]:
            add("⚠", p["name"] or "（没写工号）", p["row"], "人员名单没写工号",
                "补上工号：和卡台账对人是靠工号，没工号的人查不出有没有发卡", None)
            continue
        if p["no"] in seen_no:
            add("✘", p["no"], p["row"], f"工号「{p['no']}」重复（第 {seen_no[p['no']]} 行也有）",
                "一个人一行：重复的先合并，不然人数、缺卡和一卡多人都算不准", None)
            continue
        seen_no[p["no"]] = p["row"]
        if p["kind"] == "?":
            add("⚠", p["no"], p["row"], f"人员状态「{p['status_raw']}」认不出，按在职算",
                "状态写：在职 / 离职（试用、实习按在职算）", None)
        ppl.append(p)
    people_by_no = {p["no"]: p for p in ppl}

    # ---- 卡：按卡号去重 ----
    cs, seen_card = [], {}
    for c in cards:
        if not c["card"]:
            add("✘", c["no"] or "（没写卡号）", c["row"], "卡台账有一行没写卡号",
                "补上卡号：一卡一行，查重复和算押金都靠它", None)
            continue
        if c["card"] in seen_card:
            add("✘", c["card"], c["row"], f"卡号「{c['card']}」重复（第 {seen_card[c['card']]} 行也有）",
                "一张卡一行：重复的这一行删掉；重复的只算一次，押金不会多算", None)
            continue
        seen_card[c["card"]] = c["row"]
        cs.append(c)

    for c in cs:
        for role, raw in c["bad"]:
            add("✘", c["card"], c["row"], f"「{ROLE_NAME['card'][role]}」认不出日期：{raw}",
                "改成 2026-12-05 这样（或 Excel 日期格式、2026年12月5日、20261205）", None)
        if not c["no"]:
            add("✘", c["card"], c["row"], "这张卡没写工号", "补上工号，不然不知道是谁的卡、也没法退押金", None)
        person = people_by_no.get(c["no"])
        c["person"] = person
        c["dept_final"] = c["dept"] or (person["dept"] if person else "")
        if c["no"] and person is None:
            add("⚠", c["card"], c["row"], f"工号「{c['no']}」在人员名单里找不到",
                "核对工号是不是写错；对不上的人不参与缺卡统计，部门按卡台账上写的算", None)
        if c["kind"] == "?":
            add("⚠", c["card"], c["row"], f"卡状态「{c['status_raw']}」认不出，按在用算",
                "状态写：在用 / 已回收 / 丢失 / 作废（有回收日也认已回收）", None)
        if c["date"] is None and not any(b[0] == "date" for b in c["bad"]):
            add("⚠", c["card"], c["row"], "没填发放日", "补上发放日：算持卡多久、补办时核对要用", None)
        if c["return"] and c["date"] and c["return"] < c["date"]:
            add("✘", c["card"], c["row"],
                f"回收日 {fmt_d(c['return'])} 早于发放日 {fmt_d(c['date'])}",
                "回收不可能早于发放：多半是年份写错；改对之前这张卡按已回收算，押金先别退", None)
        if c["deposit"] is None and not c["deposit_raw"]:
            add("⚠", c["card"], c["row"], "押金没填", "填上押金（没有押金写 0）：在押和应退未退都按它算", None)
        elif c["deposit"] is not None and c["deposit"] < 0:
            add("✘", c["card"], c["row"], f"押金是负数（{c['deposit']:g}）", "押金不能是负数，改成正数或 0", None)
        if c["reissue"] is not None and c["reissue"] < 0:
            add("✘", c["card"], c["row"], f"补办次数是负数（{c['reissue']:g}）", "补办次数写 0 或正整数", None)

    # ---- 每人持卡 ----
    by_person = {}
    for c in cs:
        if c["no"]:
            by_person.setdefault(c["no"], []).append(c)
    for no, lst in by_person.items():
        held = [c for c in lst if c["kind"] in HELD]
        if len(held) >= 2:
            person = people_by_no.get(no)
            name = (person["name"] if person else lst[0]["name"]) or no
            add("⚠", f"{no} {name}", held[-1]["row"],
                f"一个人有 {len(held)} 张卡没回收（{'、'.join(c['card'] for c in held)}）",
                "确认旧卡是不是没交回：交回的补回收日，确实丢了的在备注写清；多张卡的押金可能重复收",
                q2(sum((c["deposit"] or 0) for c in held[1:])))
            for c in held[1:]:
                c["flags"].append("一人多卡")

    missing = []
    for p in ppl:
        if p["kind"] != "active":
            continue
        held = [c for c in by_person.get(p["no"], []) if c["kind"] in HELD]
        if not held:
            missing.append(p)
            add("·", f"{p['no']} {p['name']}", p["row"], f"{p['dept'] or '—'} 的在职人员还没发卡",
                "确认是还没做卡还是卡已发但没录进台账；新入职的按流程补发", None)

    # ---- 离职未回收 ----
    left_cards = []
    for c in cs:
        if c["kind"] not in HELD:
            continue
        person = c["person"]
        if person and person["kind"] == "left":
            c["flags"].append("离职未回收")
            left_cards.append(c)
            add("✘", c["card"], c["row"],
                f"{person['name']}（{person['dept'] or '—'}）已离职，卡还没回收",
                "联系本人交回卡并退押金；催不回来的从工资或结算里扣，台账把回收日补上",
                c["deposit"] or 0)

    # ---- 补办 ----
    if opts["has_reissue"]:
        reissue_n = sum(int(c["reissue"] or 0) for c in cs)
    else:
        reissue_n = sum(1 for c in cs if "补办" in c["type"] or "补办" in c["note"]

                        or "补办" in c["status_raw"])
    reissue_deposit = q2(reissue_n * opts["reissue_deposit"])

    # ---- 汇总 ----
    held_cards = [c for c in cs if c["kind"] in HELD]
    returned_cards = [c for c in cs if c["kind"] == "returned"]
    issued_nos = {c["no"] for c in held_cards if c["no"] in people_by_no}
    sums = {
        "people": len(ppl), "active": sum(1 for p in ppl if p["kind"] == "active"),
        "left": sum(1 for p in ppl if p["kind"] == "left"),
        "rows": len(cards), "cards": len(cs),
        "issued": len(issued_nos),
        "issued_active": sum(1 for p in ppl if p["kind"] == "active" and p["no"] in issued_nos),
        "missing": len(missing),
        "held_n": len(held_cards), "held_dep": q2(sum(c["deposit"] or 0 for c in held_cards)),
        "ret_n": len(returned_cards), "ret_dep": q2(sum(c["deposit"] or 0 for c in returned_cards)),
        "lost_n": sum(1 for c in cs if c["kind"] == "lost"),
        "void_n": sum(1 for c in cs if c["kind"] == "void"),
        "reissue_n": reissue_n, "reissue_dep": reissue_deposit,
        "left_n": len(left_cards), "left_dep": q2(sum(c["deposit"] or 0 for c in left_cards)),
        "multi_people": sum(1 for no, lst in by_person.items()
                            if len([c for c in lst if c["kind"] in HELD]) >= 2),
        "total_dep": q2(sum(c["deposit"] or 0 for c in cs)),
    }

    # ---- 按部门 ----
    depts, order_ = {}, []
    for p in ppl:
        d = p["dept"] or "（没写部门）"
        if d not in depts:
            depts[d] = {"people": 0, "active": 0, "left": 0, "issued": set(), "missing": 0,
                        "reissue": 0, "held": [], "left_cards": [], "multi": set()}
            order_.append(d)
        v = depts[d]
        v["people"] += 1
        v["active"] += p["kind"] == "active"
        v["left"] += p["kind"] == "left"
    for p in ppl:
        d = p["dept"] or "（没写部门）"
        held = [c for c in by_person.get(p["no"], []) if c["kind"] in HELD]
        if held:
            depts[d]["issued"].add(p["no"])
            if len(held) >= 2:
                depts[d]["multi"].add(p["no"])
            depts[d]["held"].extend(held)
        elif p["kind"] == "active":
            depts[d]["missing"] += 1
    for c in cs:
        d = (c["person"]["dept"] if c["person"] else c["dept_final"]) or "（没写部门）"
        if d not in depts:
            depts[d] = {"people": 0, "active": 0, "left": 0, "issued": set(), "missing": 0,
                        "reissue": 0, "held": [], "left_cards": [], "multi": set()}
            order_.append(d)
        if c["reissue"]:
            depts[d]["reissue"] += int(c["reissue"])
        if "离职未回收" in c["flags"]:
            depts[d]["left_cards"].append(c)
    rows_dept = []
    for d in order_:
        v = depts[d]
        rows_dept.append([d, v["people"], v["active"], v["left"], len(v["issued"]), v["missing"],
                          v["reissue"], q2(sum(c["deposit"] or 0 for c in v["held"])),
                          len(v["left_cards"]),
                          q2(sum(c["deposit"] or 0 for c in v["left_cards"])), len(v["multi"])])
    rows_dept.sort(key=lambda r: (-r[1], r[0]))

    # ---- 按类型 ----
    types, torder = {}, []
    for c in cs:
        t = c["type"] or "（没写类型）"
        if t not in types:
            types[t] = {"n": 0, "inuse": 0, "returned": 0, "lost": 0, "void": 0,
                        "held_dep": 0.0, "reissue": 0}
            torder.append(t)
        v = types[t]
        v["n"] += 1
        if c["kind"] in ("inuse", "lost", "void", "returned"):
            v[c["kind"]] += 1
        if c["kind"] in HELD:
            v["held_dep"] += c["deposit"] or 0
        v["reissue"] += int(c["reissue"] or 0)
    rows_type = [[t, types[t]["n"], types[t]["inuse"], types[t]["returned"], types[t]["lost"],
                  types[t]["void"], q2(types[t]["held_dep"]), types[t]["reissue"]] for t in torder]
    rows_type.sort(key=lambda r: -r[1])

    order_lv = {"✘": 0, "⚠": 1, "·": 2}
    probs.sort(key=lambda p: (order_lv[p[0]], p[2]))
    return {"cards": cs, "people": ppl, "by_person": by_person, "missing": missing,
            "left_cards": left_cards, "sums": sums, "dept": rows_dept, "type": rows_type,
            "probs": probs}


# ---------- Excel ----------

HEAD_FILL = "DCE6F1"
RED = "FFC7CE"
YELLOW = "FFEB9C"
GREEN = "E2EFDA"
GREY = "EDEDED"


def _head(sh, row, head, widths, h1=None):
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    if h1:
        c = sh.cell(row, 1, h1)
        c.font = Font(bold=True, size=13)
    for j, h in enumerate(head, 1):
        c = sh.cell(row, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    for j, w in enumerate(widths, 1):
        sh.column_dimensions[get_column_letter(j)].width = w


def write_xlsx(out, res, opts, base, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill

    sums = res["sums"]
    wb = Workbook()
    ws = wb.active
    ws.title = "明细"
    lines = [
        f"基准日 {base.isoformat()}　每次补办押金 {opts['reissue_deposit']:g} 元",
        f"人员 {sums['people']} 人（在职 {sums['active']}、离职 {sums['left']}）；"
        f"已发卡 {sums['issued']} 人，在职未发卡 {sums['missing']} 人",
        f"卡 {sums['cards']} 张（在用/丢失 {sums['held_n']} 张，在押 {money(sums['held_dep'])} 元；"
        f"已回收 {sums['ret_n']} 张，已退 {money(sums['ret_dep'])} 元）",
        f"补办 {sums['reissue_n']} 次 × {opts['reissue_deposit']:g} 元 = {money(sums['reissue_dep'])} 元；"
        f"离职未回收 {sums['left_n']} 张，应退未退 {money(sums['left_dep'])} 元",
    ]
    lines += list(meta)
    for i, t in enumerate(lines, 1):
        ws.cell(i, 1, t)
    hrow = len(lines) + 2
    head = ["序号", "卡号", "工号", "姓名", "部门", "人员状态", "卡类型", "发放日", "卡状态",
            "补办次数", "押金(元)", "回收日", "持卡判断", "异常"]
    _head(ws, hrow, head, [6, 12, 10, 10, 12, 9, 9, 12, 10, 9, 10, 12, 11, 26])
    ws.freeze_panes = ws.cell(hrow + 1, 4)
    kname = {"inuse": "在用", "lost": "丢失", "returned": "已回收", "void": "作废", "?": "状态认不出"}
    for k, c in enumerate(res["cards"], hrow + 1):
        person = c["person"]
        vals = [k - hrow, c["card"], c["no"], (person["name"] if person else c["name"]),
                c["dept_final"], ({"active": "在职", "left": "离职", "?": "认不出"}[person["kind"]]
                                  if person else "对不上人"),
                c["type"], c["date"], c["status_raw"] or kname[c["kind"]],
                int(c["reissue"] or 0), c["deposit"], c["return"], kname[c["kind"]],
                "；".join(c["flags"])]
        for j, v in enumerate(vals, 1):
            cell = ws.cell(k, j, v)
            if j in (8, 12):
                cell.number_format = "yyyy-mm-dd"
            elif j == 11:
                cell.number_format = "#,##0.00"
        if "离职未回收" in c["flags"]:
            for j in (6, 13, 14):
                ws.cell(k, j).fill = PatternFill("solid", fgColor=RED)
        elif c["kind"] == "returned":
            for j in range(1, len(head) + 1):
                ws.cell(k, j).fill = PatternFill("solid", fgColor=GREY)
        if "一人多卡" in c["flags"]:
            ws.cell(k, 14).fill = PatternFill("solid", fgColor=YELLOW)

    # 按部门
    sh = wb.create_sheet("按部门")
    sh["A1"] = "按部门（发放量 = 手上有卡的人数）"
    sh["A1"].font = Font(bold=True, size=13)
    _head(sh, 3, ["部门", "人数", "在职", "离职", "已发卡人数", "未发卡", "补办次数",
                  "在押押金(元)", "离职未回收卡", "应退未退(元)", "一人多卡(人)"],
          [16, 8, 8, 8, 11, 9, 9, 12, 12, 12, 11])
    ri = 4
    for r in res["dept"]:
        for j, v in enumerate(r, 1):
            cell = sh.cell(ri, j, v)
            if j in (8, 10):
                cell.number_format = "#,##0.00"
        ri += 1
    tot = ["合计", sums["people"], sums["active"], sums["left"], sums["issued"], sums["missing"],
           sums["reissue_n"], sums["held_dep"], sums["left_n"], sums["left_dep"], sums["multi_people"]]
    for j, v in enumerate(tot, 1):
        cell = sh.cell(ri, j, v)
        cell.font = Font(bold=True)
        if j in (8, 10):
            cell.number_format = "#,##0.00"

    # 按类型
    sh = wb.create_sheet("按类型")
    sh["A1"] = "按卡类型"
    sh["A1"].font = Font(bold=True, size=13)
    _head(sh, 3, ["卡类型", "卡数", "在用", "已回收", "丢失", "作废", "在押押金(元)", "补办次数"],
          [14, 8, 8, 9, 8, 8, 12, 9])
    ri = 4
    for r in res["type"]:
        for j, v in enumerate(r, 1):
            cell = sh.cell(ri, j, v)
            if j == 7:
                cell.number_format = "#,##0.00"
        ri += 1
    if not res["type"]:
        sh.cell(4, 1, "—")

    # 未回收清单
    sh = wb.create_sheet("未回收清单")
    todo = []
    for c in res["cards"]:
        if "离职未回收" in c["flags"]:
            todo.append((c, "离职未回收", "联系本人交回卡并退押金；催不回来的从结算里扣"))
        elif "一人多卡" in c["flags"]:
            todo.append((c, "一人多卡", "旧卡补回收日或写清丢失；多收的押金退掉"))
        elif c["kind"] == "lost":
            todo.append((c, "卡丢失未回收", "本人挂失的卡要补办，押金按规矩退或转新卡"))
    sh["A1"] = f"未回收清单（{len(todo)} 张）"
    sh["A1"].font = Font(bold=True, size=13)
    sh["A2"] = "按「离职未回收 → 一人多卡 → 丢失」排，重点先处理离职的（钱要退、卡要销）"
    _head(sh, 4, ["卡号", "工号", "姓名", "部门", "人员状态", "卡类型", "发放日", "押金(元)",
                  "情况", "建议"], [12, 10, 10, 12, 9, 9, 12, 10, 14, 44])
    ri = 5
    for c, why, adv in todo:
        person = c["person"]
        vals = [c["card"], c["no"], (person["name"] if person else c["name"]), c["dept_final"],
                ({"active": "在职", "left": "离职"}.get(person["kind"], "认不出") if person else "对不上人"),
                c["type"], c["date"], c["deposit"], why, adv]
        for j, v in enumerate(vals, 1):
            cell = sh.cell(ri, j, v)
            if j == 7:
                cell.number_format = "yyyy-mm-dd"
            elif j == 8:
                cell.number_format = "#,##0.00"
        if why == "离职未回收":
            sh.cell(ri, 9).fill = PatternFill("solid", fgColor=RED)
        elif why == "一人多卡":
            sh.cell(ri, 9).fill = PatternFill("solid", fgColor=YELLOW)
        ri += 1
    if not todo:
        sh.cell(5, 1, "—")
        sh.cell(5, 2, "没有未回收的卡")

    # 押金结算
    sh = wb.create_sheet("押金结算")
    sh["A1"] = "押金结算"
    sh["A1"].font = Font(bold=True, size=13)
    sh["A2"] = f"基准日 {base.isoformat()}；押金按卡台账的押金列算，补办押金按每次 {opts['reissue_deposit']:g} 元算"
    _head(sh, 4, ["项目", "张数 / 次数", "金额(元)", "说明"], [26, 12, 12, 46])
    items = [
        ["在押押金（未回收卡）", sums["held_n"], sums["held_dep"], "人还在用、押金还没退的卡"],
        ["其中：离职未回收（应退未退）", sums["left_n"], sums["left_dep"], "人已离职、卡没交回，这笔押金要退或从结算里扣"],
        ["已退押金（已回收卡）", sums["ret_n"], sums["ret_dep"], "卡已交回、押金已退或已冲抵"],
        ["补办押金应收", sums["reissue_n"], sums["reissue_dep"], f"补办 {sums['reissue_n']} 次 × {opts['reissue_deposit']:g} 元"],
        ["押金总额（发出过的卡）", sums["cards"], sums["total_dep"], "在押 + 已退，和收到的押金对一下"],
    ]
    ri = 5
    for r in items:
        for j, v in enumerate(r, 1):
            cell = sh.cell(ri, j, v)
            if j == 3:
                cell.number_format = "#,##0.00"
        ri += 1

    # 异常清单
    sh = wb.create_sheet("异常清单")
    sh["A1"] = "异常清单"
    sh["A1"].font = Font(bold=True, size=13)
    sh["A2"] = "✘ 必须改（发放量和押金会算错）；⚠ 要核对；· 提前知道"
    _head(sh, 4, ["等级", "对象", "行号", "问题", "怎么改", "涉及金额(元)"], [6, 18, 7, 50, 46, 12])
    ri = 5
    for lv, who, rn, what, fix, amt in res["probs"]:
        for j, v in enumerate([lv, who, rn, what, fix, amt], 1):
            cell = sh.cell(ri, j, v)
            if j == 6:
                cell.number_format = "#,##0.00"
        if lv == "✘":
            sh.cell(ri, 1).fill = PatternFill("solid", fgColor=RED)
        elif lv == "⚠":
            sh.cell(ri, 1).fill = PatternFill("solid", fgColor=YELLOW)
        ri += 1
    if ri == 5:
        sh.cell(5, 1, "—")
        sh.cell(5, 2, "没有发现异常")

    wb.save(str(out))


# ---------- 命令 ----------

def base_date(a):
    if getattr(a, "as_of", None):
        d = parse_date(a.as_of)
        if d is None:
            raise hk.UserError("--as-of 要写成 2026-12-05 这样")
        return d
    return date.today()


def opts_from(a):
    v = getattr(a, "reissue_deposit", None)
    if v is None:
        v = REISSUE_DEPOSIT
    if v < 0:
        raise hk.UserError("补办押金不能是负数")
    return {"reissue_deposit": float(v)}


def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    sheets = read_sheets(f)
    got = pick_kinds(sheets, {"people", "card"})
    sep_people = getattr(a, "people", None)
    if "people" not in got and not sep_people:
        raise hk.UserError("没认出人员名单：表头至少要有 工号 和 部门（或姓名），且不能有卡号列；"
                           "人员名单在另一个文件里就用 --people 指定")
    if "card" not in got:
        raise hk.UserError("没认出卡台账：表头至少要有 卡号 和 工号（或姓名）")

    name, rows, hrow, ccols = got["card"]
    cards = parse_cards(rows, hrow, ccols)
    if not cards:
        raise hk.UserError("卡台账的表头认出来了，但一张卡也没读到：检查是不是从表头下面就开始空着")

    if sep_people:
        pf = hk.need_file(sep_people, ".xlsx", ".xlsm", ".csv", ".xls")
        pg = pick_kinds(read_sheets(pf), {"people"})
        if "people" not in pg:
            raise hk.UserError("--people 这个文件里没认出人员名单：表头要有 工号 和 部门/姓名")
        nm, rws, hr, cl = pg["people"]
        people = parse_people(rws, hr, cl)
        got["people"] = (f"{pf.name} · {nm}", rws, hr, cl)
    else:
        name, rows, hrow, pcols = got["people"]
        people = parse_people(rows, hrow, pcols)
    if not people:
        raise hk.UserError("人员名单的表头认出来了，但一个人也没读到：检查是不是从表头下面就开始空着")

    opts = opts_from(a)
    opts["has_reissue"] = "reissue" in ccols
    base = base_date(a)
    res = compute(people, cards, opts, base)
    res["got"] = got
    res["ccols"] = ccols
    res["base"] = base
    return f, res


def cmd_ledger(a):
    f, res = load(a)
    out_dir = Path(a.out_dir).expanduser() if getattr(a, "out_dir", None) else Path.cwd()
    xls = hk.new_path(out_dir / "工牌台账.xlsx")
    s, opts, base = res["sums"], opts_from(a), res["base"]
    got = res["got"]

    srcs = [f"{KIND_NAME[k]}「{got[k][0]}」" for k in ("people", "card") if k in got]
    meta = [f"数据来源：{f.name}（{'、'.join(srcs)}）；按 {base.isoformat()} 算，表改过之后要重新跑。"]
    if not res["ccols"]:
        meta.append("卡台账没有补办次数字段：补办次数按类型/备注里写「补办」的行数算。")
    write_xlsx(xls, res, opts, base, meta)

    bad = [p for p in res["probs"] if p[0] == "✘"]
    warn = [p for p in res["probs"] if p[0] == "⚠"]
    info = [p for p in res["probs"] if p[0] == "·"]

    print(f"读表：{f.name}　人员「{got['people'][0]}」（{s['people']} 人）、"
          f"卡台账「{got['card'][0]}」（{s['rows']} 行，卡号去重后 {s['cards']} 张）")
    print(f"基准日 {base.isoformat()}　认出卡台账 {len(res['ccols'])} 列："
          + "、".join(ROLE_NAME["card"][r] for r in CARD_ORDER if r in res["ccols"]))

    print(f"\n一、发放：人员 {s['people']} 人（在职 {s['active']}、离职 {s['left']}）；"
          f"已发卡 {s['issued']} 人（其中在职 {s['issued_active']} 人）；在职未发卡 {s['missing']} 人")
    if res["missing"]:
        print("    缺卡：" + "、".join(f"{p['no']} {p['name']}" for p in res["missing"][:8])
              + ("…" if len(res["missing"]) > 8 else ""))

    print(f"\n二、补办：{s['reissue_n']} 次 × {opts['reissue_deposit']:g} 元 = {money(s['reissue_dep'])} 元")
    print(f"三、押金：在押 {s['held_n']} 张 {money(s['held_dep'])} 元；已退 {s['ret_n']} 张 "
          f"{money(s['ret_dep'])} 元；押金总额 {money(s['total_dep'])} 元")
    print(f"四、离职未回收：{s['left_n']} 张，应退未退 {money(s['left_dep'])} 元"
          + (f"；一人多卡 {s['multi_people']} 人" if s["multi_people"] else "")
          + (f"；丢失未回收 {s['lost_n']} 张" if s["lost_n"] else ""))

    if res["dept"]:
        print("\n五、按部门（发放量 = 手上有卡的人数）")
        rows = [[r[0][:12], r[1], r[4], r[5], r[8], money(r[9])] for r in res["dept"][:10]]
        print_table(["部门", "人数", "已发卡", "未发卡", "离职未回收", "应退未退"], rows)
        if len(res["dept"]) > 10:
            print(f"  （还有 {len(res['dept']) - 10} 个部门，见「按部门」表）")

    print(f"\n六、异常：✘ {len(bad)} 条、⚠ {len(warn)} 条、· {len(info)} 条")
    show = (bad + warn)[:8]
    if show:
        for lv, who, rn, what, fix, amt in show:
            print(f"  {lv} {who}（第 {rn} 行）{what}")
    elif not info:
        print("  没有发现异常。")

    print("\n已生成：")
    print(f"  {xls}")
    print("    6 张表：明细（一卡一行）、按部门、按类型、未回收清单、押金结算、异常清单")
    print("\n口径：发卡按「手上有未回收的卡」算；押金按卡台账的押金列；补办押金 = 补办次数 × 每次标准。")
    return 0


def cmd_check(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    _, res = load(a)
    bad = [p for p in res["probs"] if p[0] == "✘"]
    warn = [p for p in res["probs"] if p[0] == "⚠"]
    info = [p for p in res["probs"] if p[0] == "·"]
    got = res["got"]

    print(f"工牌台账数据检查：{f.name}　基准日 {res['base'].isoformat()}")
    print("读到的表：" + "、".join(f"{KIND_NAME[k]}「{got[k][0]}」" for k in ("people", "card") if k in got))
    print()

    def dump(items, tag, head):
        if not items:
            print(f"{tag} {head}（0）")
            return
        print(f"{tag} {head}（{len(items)}）")
        for i, (lv, who, rn, what, fix, amt) in enumerate(items, 1):
            print(f"  {i}. {who}（第 {rn} 行）　{what}")
            print(f"     怎么改：{fix}")

    dump(bad, "✘", "必须改：不改的话发放量、押金和未回收都算不准")
    print()
    dump(warn, "⚠", "留意：人和卡对不上、一人多卡")
    print()
    dump(info, "·", "看情况：在职还没发卡的人")
    print(f"\n合计：✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")

    ok, lines = selftest()
    print(f"\n内置自检：{sum(1 for x in lines if x[0])}/{len(lines)} 通过")
    for good, text in lines:
        if not good:
            print(f"  ✘ {text}")
    if bad or not ok:
        print("先把 ✘ 和自检失败处理掉，再跑 ledger；不然押金结算不可信。")
        return 2
    print("✘ 没有，自检全过；可以跑 ledger 出台账和押金结算。")
    return 0


# ---------- 内置自检 ----------

def _p(no, name, dept, status="在职", row=0):
    return {"row": row, "no": no, "name": name, "dept": dept, "job": "", "status_raw": status,
            "kind": person_kind(status), "hire": None, "bad": []}


def _c(card, no, name, dept, d, typ="正式", deposit=20.0, status="在用", reissue=0,
       ret=None, row=0):
    return {"row": row, "card": card, "no": no, "name": name, "dept": dept, "type": typ,
            "status_raw": status, "note": "", "date": d, "return": ret, "deposit": deposit,
            "deposit_raw": "", "reissue": reissue, "kind": card_kind(status, ret), "bad": [],
            "flags": []}


def _opts(dep=REISSUE_DEPOSIT, has_reissue=True):
    return {"reissue_deposit": dep, "has_reissue": has_reissue}


def selftest():
    out = []

    def chk(name, got, want):
        ok = got == want
        out.append((ok, f"{name}：得到 {got!r}，应为 {want!r}"))
        return ok

    base = date(2026, 12, 6)
    d0 = date(2024, 5, 6)
    d1 = date(2025, 6, 1)

    # 120 人：行政 21（1 人离职）、生产 81（2 人离职）、销售 18
    people = []
    for i in range(1, 22):
        people.append(_p(f"X{i:03d}", f"行政{i}", "行政", "离职" if i == 1 else "在职"))
    for i in range(1, 82):
        people.append(_p(f"S{i:03d}", f"生产{i}", "生产", "离职" if i <= 2 else "在职"))
    for i in range(1, 19):
        people.append(_p(f"M{i:03d}", f"销售{i}", "销售", "在职"))

    # 发卡 118 人：行政缺 X002、生产缺 S005
    skip = {"X002", "S005"}
    issued = [p for p in people if p["no"] not in skip]
    cards = [_c(f"K-{i:04d}", p["no"], p["name"], p["dept"], d0) for i, p in enumerate(issued, 1)]
    chk("人员 120 人", len(people), 120)
    chk("已发卡 118 人（人员数 − 缺卡）", len(issued), 118)

    # 补办 5 次：4 张旧卡已回收，1 张没回收（一人两卡）
    for k, i in enumerate([0, 1, 2, 3], 1):
        cards[i]["kind"] = "returned"
        cards[i]["status_raw"] = "已回收"
        cards[i]["return"] = date(2025, 7, k)
    reissue_cards = [_c(f"K-2{k:03d}", cards[k - 1]["no"], cards[k - 1]["name"],
                        cards[k - 1]["dept"], date(2025, 7, k + 1), reissue=1) for k in range(1, 6)]
    all_cards = cards + reissue_cards

    res = compute(people, all_cards, _opts(), base)
    s = res["sums"]
    chk("已发卡 118 人", s["issued"], 118)
    chk("在职未发卡 2 人", s["missing"], 2)
    chk("补办 5 次", s["reissue_n"], 5)
    chk("补办押金 5 次 × 20 元 = 100 元", s["reissue_dep"], 100.0)
    chk("离职未回收 3 张（3 个离职人员各一张）", s["left_n"], 3)
    chk("离职应退未退 3 × 20 = 60 元", s["left_dep"], 60.0)
    chk("一人多卡 1 人", s["multi_people"], 1)
    chk("在押 119 张", s["held_n"], 119)
    chk("在押押金 2380 元", s["held_dep"], 2380.0)
    dept = {r[0]: r for r in res["dept"]}
    chk("行政发放 20 人", dept["行政"][4], 20)
    chk("生产发放 80 人", dept["生产"][4], 80)
    chk("销售发放 18 人", dept["销售"][4], 18)

    # 卡号重复：只算一次
    dup = all_cards + [_c(all_cards[5]["card"], all_cards[5]["no"], all_cards[5]["name"],
                          all_cards[5]["dept"], d0)]
    res2 = compute(people, dup, _opts(), base)
    chk("卡号重复只算一张", res2["sums"]["cards"], len(all_cards))
    chk("卡号重复有 ✘ 提示", any(p[0] == "✘" and "重复" in p[3] for p in res2["probs"]), True)

    # 回收日早于发放日
    bad_card = _c("K-9999", "S003", "生产3", "生产", date(2026, 9, 1), status="已回收",
                  ret=date(2026, 8, 15))
    res3 = compute(people, all_cards + [bad_card], _opts(), base)
    chk("回收日早于发放日 → 报 ✘",
        any(p[0] == "✘" and "早于发放日" in p[3] for p in res3["probs"]), True)

    # 卡号对不上人
    res4 = compute(people, all_cards + [_c("K-9998", "Z999", "查无此人", "行政", d0)], _opts(), base)
    chk("工号对不上人 → 报 ⚠",
        any(p[0] == "⚠" and "找不到" in p[3] for p in res4["probs"]), True)

    # 已回收的不算在押、不算缺卡
    res5 = compute(people[:3], [_c("K-1", "X001", "行政1", "行政", d0, status="已回收",
                                   ret=date(2025, 1, 1))], _opts(), base)
    chk("已回收的卡不算在押", res5["sums"]["held_n"], 0)
    chk("卡已回收的在职人员算未发卡（离职的不算）", res5["sums"]["missing"], 2)

    return all(x[0] for x in out), out


def cmd_selftest(a):
    ok, lines = selftest()
    print("工牌台账内置自检（用代码里的小例子逐项断言，不读文件）")
    for good, text in lines:
        print(("  ✔ " if good else "  ✘ ") + text)
    print(f"\n{sum(1 for x in lines if x[0])}/{len(lines)} 通过")
    return 0 if ok else 2


# ---------- 示例数据 ----------

SURNAMES = ["张", "王", "李", "赵", "刘", "陈", "杨", "黄", "周", "吴",
            "徐", "孙", "马", "朱", "胡", "郭", "何", "高", "林", "罗"]
GIVEN = ["伟", "芳", "娜", "敏", "静", "丽"]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    base = base_date(a)

    people = []
    for i in range(120):
        no = f"E{i + 1:03d}"
        name = SURNAMES[i // 6] + GIVEN[i % 6]
        if i < 21:
            dept = "行政"
        elif i < 102:
            dept = "生产"
        else:
            dept = "销售"
        status = "在职"
        if i == 0 or i in (21, 22):
            status = "离职"
        people.append((no, name, dept, status,
                       date(2019, 3, 1) + timedelta(days=(i * 37) % 2400)))

    # 发卡：除了 E002（行政）和 E022（生产），其余 118 人都发了卡
    skip = {"E002", "E030"}
    cards = []
    for k, (no, name, dept, status, hire) in enumerate(people, 1):
        if no in skip:
            continue
        cards.append([f"K-{1000 + k}", no, name, dept,
                      date(2020, 6, 1) + timedelta(days=(k * 53) % 1600),
                      "正式" if k % 10 else "门禁", 20, "在用", 0, None])
    # 5 次补办（E003～E007）：前 4 张旧卡已回收，第 5 张没回收 → 一人两卡 1 例
    for k in range(5):
        old = cards[1 + k]
        new_date = old[4] + timedelta(days=400)
        if k < 4:
            old[7] = "已回收"
            old[9] = new_date + timedelta(days=3)
        # 第 3 张旧卡的回收日故意写成早于发放日
        if k == 2:
            old[9] = old[4] - timedelta(days=10)
        cards.append([f"K-{2000 + k}", old[1], old[2], old[3], new_date, old[5], 20, "在用", 1, None])
    # 故意：卡号重复一行（复制第 11 张卡）
    cards.append(list(cards[10]))

    # 部门分布检查用：E002 行政、E022 生产 缺卡 → 行政发 20、生产发 80、销售 18
    out = Path(a.out).expanduser() if a.out else Path.cwd() / "工牌数据.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "工牌数据.xlsx"
    out = hk.new_path(out)

    wb = Workbook()
    head_fill = PatternFill("solid", fgColor="DCE6F1")

    def sheet(title, h1, head, rows, widths, date_cols=(), num_cols=(), first=False):
        sh = wb.active if first else wb.create_sheet(title)
        sh.title = title
        c = sh.cell(1, 1, h1)
        c.font = Font(bold=True, size=12)
        for j, h in enumerate(head, 1):
            c = sh.cell(2, j, h)
            c.font = Font(bold=True)
            c.fill = head_fill
            c.alignment = Alignment(horizontal="center")
        for i, r in enumerate(rows, 3):
            for j, v in enumerate(r, 1):
                c = sh.cell(i, j, v)
                if j in date_cols:
                    c.number_format = "yyyy-mm-dd"
                elif j in num_cols:
                    c.number_format = "#,##0.00"
        for j, w in enumerate(widths, 1):
            sh.column_dimensions[get_column_letter(j)].width = w
        return sh

    sheet("人员名单", "示例人员名单（120 人：行政 21、生产 81、销售 18；姓名都是化名）",
          ["工号", "姓名", "部门", "状态", "入职日"],
          [list(r) for r in people], [10, 10, 10, 8, 12], date_cols=(5,), first=True)

    sheet("卡台账", "示例卡台账（一行一张卡；补办的卡多一行，卡号是编的）",
          ["卡号", "工号", "姓名", "部门", "发放日", "类型", "押金", "状态", "补办次数", "回收日"],
          cards, [10, 10, 10, 10, 12, 8, 8, 10, 9, 12],
          date_cols=(5, 10), num_cols=(7,))

    wb.save(str(out))

    print(f"已存：{out}（两张表：人员名单、卡台账）")
    print(f"人员 120 人（在职 117、离职 3）；卡台账 {len(cards)} 行（其中 1 行是重复卡号），"
          f"118 人发了卡，5 次补办。")
    print("这份示例故意留了 5 处问题，用来试 check 能不能找出来：")
    print("  1. E001、E022、E023 已离职，卡还挂着「在用」没回收（3 张，押金 60 元应退未退）")
    print("  2. 有一人拿了新卡、旧卡没回收（一人两卡 1 例）")
    print("  3. 卡号 K-1012 记了两行（卡号重复，只算一次）")
    print("  4. 一张旧卡的回收日早于发放日（日期倒挂）")
    print("  5. E002、E030 在职但没发卡（缺 2 人）")
    print("\n另：5 次补办 × 20 元 = 补办押金 100 元；按部门发放：行政 20、生产 80、销售 18。")
    print("\n接着跑：ledger 工牌数据.xlsx　和　check 工牌数据.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读人员名单和卡台账，能写台账 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    print("本技能不需要 Word、不需要联网。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="bl.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("ledger", help="出工牌卡台账、未回收清单和押金结算")
    c.add_argument("file")
    c.add_argument("--people", help="人员名单在另一个文件里时指定它")
    c.add_argument("--reissue-deposit", type=float, help="每次补办收多少押金（默认 20 元）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c.add_argument("--as-of", help="按哪天算（默认今天），试数据时用")
    c = s.add_parser("check", help="查工牌数据 + 跑内置自检")
    c.add_argument("file")
    c.add_argument("--people")
    c.add_argument("--reissue-deposit", type=float)
    c.add_argument("--as-of", help="按哪天算（默认今天）")
    c = s.add_parser("selftest", help="只跑内置自检，不读文件")
    c = s.add_parser("sample", help="造一份示例工牌台账（120 人、124 行卡，故意留问题）")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    c.add_argument("--as-of", help="按哪天算（默认今天）")
    return hk.run(p, {"ledger": cmd_ledger, "check": cmd_check, "selftest": cmd_selftest,
                      "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
