"""月末结账检查：读试算平衡表（科目编码、名称、类别、期初/本期/期末借贷）和检查项表
（检查项、状态、负责人、备注），核对期初、本期、期末借贷平衡，资产 = 负债 + 权益，
损益类期末应为 0，往来科目余额方向，算检查项完成率并列未完成项，
查科目编码重复、类别不认识、检查项缺失、状态不认识。
出结账检查表、问题清单、汇总三份 Excel。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
import unicodedata
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

Z = Decimal("0")
TOL = Decimal("0.01")

# ---------- 表头 ----------

TB_ALIASES = {
    "code": ("科目编码", "科目代码", "会计科目编码", "科目编号", "编码", "代码", "科目号"),
    "name": ("科目名称", "会计科目", "科目全称", "科目", "名称"),
    "cat": ("类别", "科目类别", "科目类型", "类型", "科目分类"),
    "ob_d": ("期初借方", "期初借", "期初余额借方", "期初借方余额", "年初借方"),
    "ob_c": ("期初贷方", "期初贷", "期初余额贷方", "期初贷方余额", "年初贷方"),
    "pd_d": ("本期借方", "本期借", "本期发生额借方", "本期借方发生额", "借方发生额"),
    "pd_c": ("本期贷方", "本期贷", "本期发生额贷方", "本期贷方发生额", "贷方发生额"),
    "eb_d": ("期末借方", "期末借", "期末余额借方", "期末借方余额"),
    "eb_c": ("期末贷方", "期末贷", "期末余额贷方", "期末贷方余额"),
}
TB_ORDER = ["code", "name", "cat", "ob_d", "ob_c", "pd_d", "pd_c", "eb_d", "eb_c"]
TB_NAME = {"code": "科目编码", "name": "科目名称", "cat": "类别", "ob_d": "期初借方",
           "ob_c": "期初贷方", "pd_d": "本期借方", "pd_c": "本期贷方",
           "eb_d": "期末借方", "eb_c": "期末贷方"}

CHK_ALIASES = {
    "item": ("检查项", "检查项目", "检查内容", "结账检查项", "事项", "项目"),
    "status": ("状态", "完成情况", "是否完成", "完成状态", "进度"),
    "owner": ("负责人", "责任人", "经办人", "承办人", "负责人姓名", "人员"),
    "note": ("备注", "说明", "备注说明", "情况说明"),
}
CHK_ORDER = ["item", "status", "owner", "note"]
CHK_NAME = {"item": "检查项", "status": "状态", "owner": "负责人", "note": "备注"}

CAT_MAP = {
    "资产": "资产", "资产类": "资产", "流动资产": "资产", "非流动资产": "资产",
    "负债": "负债", "负债类": "负债", "流动负债": "负债", "非流动负债": "负债",
    "权益": "权益", "权益类": "权益", "所有者权益": "权益", "所有者权益类": "权益", "净资产": "权益",
    "收入": "收入", "收入类": "收入",
    "费用": "费用", "费用类": "费用", "成本": "费用", "成本费用": "费用", "成本类": "费用",
}
CATS = ("资产", "负债", "权益", "收入", "费用")

DONE = ("已完成", "完成", "已办", "已做", "已结", "done", "ok", "是", "√", "y")
UNDONE = ("未完成", "未办", "没完成", "未做", "待办", "待处理", "否", "×", "n", "no")
NA = ("不适用", "不涉及", "跳过", "n/a", "na", "无", "—", "-", "不用")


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


def find_header(rows, aliases, order, need):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, aliases, order)
        if not all(k in cols for k in need):
            continue
        sc = len(cols) * 10 + sum(2 for k in need if k in cols)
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


# ---------- 解析 ----------

def parse_dec(v):
    if v is None or isinstance(v, bool):
        return Z
    if isinstance(v, (int, float)):
        return Decimal(str(v))
    s = str(v).strip()
    if not s:
        return Z
    s = s.replace(",", "").replace("，", "").replace("¥", "").replace("￥", "")
    s = s.replace(" ", "").replace("元", "")
    neg = False
    if s.startswith("(") and s.endswith(")"):
        neg, s = True, s[1:-1]
    if s.startswith("－") or s.startswith("−"):
        neg, s = True, s[1:]
    if not re.fullmatch(r"[+-]?\d+(\.\d+)?", s):
        return None
    try:
        d = Decimal(s)
    except InvalidOperation:
        return None
    return -d if neg else d


def norm_cat(v):
    t = norm(v)
    return CAT_MAP.get(t)


def norm_status(v):
    t = norm(v)
    if not t:
        return None
    for a in UNDONE:
        if t == a:
            return "未完成"
    for a in NA:
        if t == a:
            return "不适用"
    for a in DONE:
        if t == a:
            return "已完成"
    return None


def parse_tb(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        name = str(g("name") or "").strip()
        code = str(g("code") or "").strip()
        if not code and not name:
            continue
        if name.startswith(("合计", "小计", "总计", "本页合计")):
            continue
        rec = {"row": i + 1, "code": code, "name": name,
               "cat_raw": str(g("cat") or "").strip(), "cat": norm_cat(g("cat")),
               "bad": []}
        for k in ("ob_d", "ob_c", "pd_d", "pd_c", "eb_d", "eb_c"):
            val = g(k)
            d = parse_dec(val)
            if d is None:
                rec["bad"].append(k)
                d = Z
            rec[k] = d
        out.append(rec)
    return out


def parse_chk(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        out.append({"row": i + 1, "item": str(g("item") or "").strip(),
                    "status_raw": str(g("status") or "").strip(),
                    "status": norm_status(g("status")),
                    "owner": str(g("owner") or "").strip(),
                    "note": str(g("note") or "").strip()})
    return out


# ---------- 计算 ----------

def q(x):
    return (x if isinstance(x, Decimal) else Decimal(str(x))).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def money(x):
    return "—" if x is None else f"{x:,.2f}"


def side_ok(a, b, tol):
    return abs(a - b) <= tol


def wang_dir(name):
    """往来科目正常余额方向：应收/预付在借方，应付/预收在贷方。"""
    if "预收" in name:
        return "credit"
    if "预付" in name:
        return "debit"
    if "应收" in name:
        return "debit"
    if "应付" in name:
        return "credit"
    return None


def analyze(tb, chk, tol):
    problems = []

    def add(lv, row, who, what, fix, src="tb"):
        where = ("汇总" if not row
                 else f"{'科目表' if src == 'tb' else '检查项'}第 {row} 行")
        problems.append({"lv": lv, "row": row, "who": who or "", "what": what,
                         "fix": fix, "src": src, "where": where})

    by = {c: [] for c in CATS}
    for r in tb:
        if r["cat"] in by:
            by[r["cat"]].append(r)

    # 单行检查
    seen = {}
    for r in tb:
        who = f"{r['code']} {r['name']}".strip()
        if not r["code"]:
            add("⚠", r["row"], r["name"], "缺科目编码", "补上科目编码；科目编码重复和排序都要用它")
        if not r["name"]:
            add("⚠", r["row"], r["code"], "缺科目名称", "补上科目名称，报表里显示的是名称")
        if r["cat_raw"] and r["cat"] is None:
            add("✘", r["row"], who, f"类别不认识：{r['cat_raw']}",
                "只填 资产 / 负债 / 权益 / 收入 / 费用；类别错了，资产 = 负债 + 权益就算不对")
        elif not r["cat_raw"]:
            add("✘", r["row"], who, "类别空着",
                "填 资产 / 负债 / 权益 / 收入 / 费用；空着的科目不进类别汇总")
        if r["code"]:
            if r["code"] in seen:
                add("✘", r["row"], who,
                    f"科目编码重复：第 {seen[r['code']]} 行也是 {r['code']}",
                    "一个编码只能有一行；同一科目分了明细的，编码要往下加级（如 1122.01）")
            else:
                seen[r["code"]] = r["row"]
        if r["bad"]:
            names = "、".join(TB_NAME[k] for k in r["bad"])
            add("✘", r["row"], who, f"金额认不出：{names}",
                "填数字，空着就是 0；别写「-」「/」「待定」")
        for k in ("ob_d", "ob_c", "pd_d", "pd_c", "eb_d", "eb_c"):
            if r[k] < 0:
                add("⚠", r["row"], who, f"{TB_NAME[k]}是负数：{money(r[k])}",
                    "借方、贷方都写正数，方向靠填在哪一栏区分；负数会让合计变小")
        if r["ob_d"] and r["ob_c"]:
            add("⚠", r["row"], who, "期初借方和贷方都有金额",
                "同一个科目期初只能有一个方向；两边都有，多半是没抵销或填错了行")
        if r["eb_d"] and r["eb_c"]:
            add("⚠", r["row"], who, "期末借方和贷方都有金额",
                "同一个科目期末只能有一个方向；两边都有，余额和合计都会虚")
        net = r["eb_d"] - r["eb_c"]
        calc = r["ob_d"] - r["ob_c"] + r["pd_d"] - r["pd_c"]
        if abs(net - calc) > tol:
            add("⚠", r["row"], who,
                f"期末余额对不上：期初＋本期借－本期贷 = {money(calc)}，期末净额 {money(net)}，"
                f"差 {money(net - calc)}",
                "期初、本期发生额、期末余额三组数要挂钩；先看这一行是不是漏填了一栏")

    # 借贷平衡
    def tot(k):
        return sum((r[k] for r in tb), Z)

    bal = {}
    for key, (kd, kc, label) in {
        "open": ("ob_d", "ob_c", "期初余额"),
        "period": ("pd_d", "pd_c", "本期发生额"),
        "end": ("eb_d", "eb_c", "期末余额"),
    }.items():
        d, c = q(tot(kd)), q(tot(kc))
        diff = q(d - c)
        ok = abs(diff) <= tol
        bal[key] = {"d": d, "c": c, "diff": diff, "ok": ok}
        if not ok:
            add("✘", None, label, f"{label}借贷不平：借方 {money(d)}，贷方 {money(c)}，差 {money(diff)}",
                "把差的那笔找出来：一分两分是四舍五入，整数多半是漏了一笔或填错栏；"
                "借贷不平的账不能结")

    # 类别汇总
    cat = {}
    for c in CATS:
        rows = by[c]
        d = q(sum((r["eb_d"] for r in rows), Z))
        cr = q(sum((r["eb_c"] for r in rows), Z))
        if c in ("资产", "收入", "费用"):
            bal_amt = q(d - cr)
        else:
            bal_amt = q(cr - d)
        cat[c] = {"n": len(rows), "d": d, "c": cr, "bal": bal_amt}

    asset = cat["资产"]["bal"]
    liab = cat["负债"]["bal"]
    equity = cat["权益"]["bal"]
    gap = q(asset - (liab + equity))
    ident_ok = abs(gap) <= tol
    if not ident_ok:
        add("✘", None, "资产＝负债＋权益",
            f"资产 {money(asset)} ≠ 负债 {money(liab)} + 权益 {money(equity)} = "
            f"{money(q(liab + equity))}，差 {money(gap)}",
            "先看损益有没有结转干净，再看有没有科目类别填错；两边差的钱一定在表里某一处")

    # 损益结转
    pl = {}
    unclosed = []
    for c in ("收入", "费用"):
        rows = by[c]
        net = q(sum((r["eb_d"] - r["eb_c"] for r in rows), Z))
        pl[c] = {"n": len(rows), "net": net}
        if abs(net) > tol:
            unclosed.append((c, net))
    for c, net in unclosed:
        add("⚠", None, "损益结转",
            f"{c}类期末还有余额 {money(net)}，看着像没结转",
            f"月末把{c}类科目结转到本年利润：期末余额应该是 0；结转完资产自然等于负债 + 权益")
    pl_total = q(sum((v["net"] for v in pl.values()), Z))

    # 往来方向
    wang = []
    for r in tb:
        if r["cat"] not in ("资产", "负债"):
            continue
        want = wang_dir(r["name"])
        if not want:
            continue
        net = r["eb_d"] - r["eb_c"]
        who = f"{r['code']} {r['name']}".strip()
        if want == "debit" and net < -tol:
            wang.append({"row": r["row"], "who": who, "want": "借方", "net": q(net)})
            add("⚠", r["row"], who,
                f"往来科目余额方向异常：应收/预付类期末是贷方余额 {money(-net)}",
                "客户多付或预付退回造成的，转成应付/预收挂账；长期挂着说明往来款没核对")
        elif want == "credit" and net > tol:
            wang.append({"row": r["row"], "who": who, "want": "贷方", "net": q(net)})
            add("⚠", r["row"], who,
                f"往来科目余额方向异常：应付/预收类期末是借方余额 {money(net)}",
                "多付供应商或预收退款造成的，转成应收/预付挂账；也可能漏挂了一笔发票")

    # 检查项
    n_total = len(chk)
    n_done = sum(1 for c in chk if c["status"] == "已完成")
    n_na = sum(1 for c in chk if c["status"] == "不适用")
    n_undone = sum(1 for c in chk if c["status"] == "未完成")
    n_bad = sum(1 for c in chk if c["status"] is None)
    denom = n_total - n_na
    rate = (Decimal(n_done) / Decimal(denom)) if denom > 0 else None
    undone_list = []
    for c in chk:
        if not c["item"]:
            add("✘", c["row"], "（空白）", "检查项名称空着", src="chk", fix=
                "补上检查项名称；空行删掉，别留着占一行")
        if c["status"] is None:
            add("⚠", c["row"], c["item"] or "（空白）",
                f"状态不认识：{c['status_raw'] or '（空）'}", src="chk", fix=
                "只填 已完成 / 未完成 / 不适用；「进行中」这种既不算完成也不算未完成，"
                "要么写未完成，要么先做完")
        if c["status"] == "未完成":
            undone_list.append(c)
            if not c["owner"]:
                add("⚠", c["row"], c["item"], "未完成的检查项没有负责人",
                    "写清楚谁负责；没人认领的检查项月底一定拖", src="chk")
        elif c["status"] == "已完成" and not c["owner"]:
            add("·", c["row"], c["item"], "已完成的检查项没写负责人",
                "补上经办人，方便复核时找人", src="chk")
    if denom <= 0 and n_total:
        add("⚠", None, "检查项", "除了不适用，没有其他检查项",
            "核对一下状态是不是都填成不适用了")

    return {
        "tb": tb, "chk": chk, "by": by, "cat": cat, "bal": bal,
        "asset": asset, "liab": liab, "equity": equity, "gap": gap, "ident_ok": ident_ok,
        "pl": pl, "unclosed": unclosed, "pl_total": pl_total,
        "wang": wang,
        "n_total": n_total, "n_done": n_done, "n_undone": n_undone, "n_na": n_na, "n_bad": n_bad,
        "rate": rate, "undone": undone_list,
        "problems": problems, "tol": tol,
    }


# ---------- 控制台 ----------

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


def mark(ok):
    return "✔" if ok else "✘"


def build_summary(res):
    print("一、借贷平衡")
    rows = []
    for key, label in (("open", "期初余额"), ("period", "本期发生额"), ("end", "期末余额")):
        b = res["bal"][key]
        rows.append([label, money(b["d"]), money(b["c"]), money(b["diff"]), mark(b["ok"])])
    print_table(["项目", "借方合计", "贷方合计", "差额", "结论"], rows)

    print("\n二、资产 = 负债 + 权益（按类别期末余额）")
    rows = []
    for c in CATS:
        v = res["cat"][c]
        rows.append([c, v["n"], money(v["d"]), money(v["c"]), money(v["bal"])])
    print_table(["类别", "科目数", "期末借方", "期末贷方", "余额"], rows)
    print(f"  资产 {money(res['asset'])} ＝ 负债 {money(res['liab'])} + 权益 {money(res['equity'])}"
          f" = {money(q(res['liab'] + res['equity']))}，差 {money(res['gap'])}  {mark(res['ident_ok'])}")

    print("\n三、损益结转")
    for c in ("收入", "费用"):
        v = res["pl"][c]
        print(f"  {c}类 {v['n']} 个科目，期末余额合计 {money(v['net'])}"
              + ("  ✔ 已结转" if abs(v["net"]) <= res["tol"] else "  ⚠ 没结转干净"))

    print("\n四、往来科目")
    if res["wang"]:
        for w in res["wang"]:
            print(f"  ⚠ 第 {w['row']} 行　{w['who']}：正常应在{w['want']}，实际期末净额 {money(w['net'])}")
    else:
        print("  没发现方向异常的应收/应付/预收/预付。")

    print(f"\n五、检查项：{res['n_total']} 项，已完成 {res['n_done']}，未完成 {res['n_undone']}，"
          f"不适用 {res['n_na']}" + (f"，状态不认识 {res['n_bad']}" if res["n_bad"] else ""))
    if res["rate"] is not None:
        print(f"  完成率 = {res['n_done']} ÷（{res['n_total']} − {res['n_na']} 项不适用）"
              f" = {res['rate'] * 100:.1f}%")
    if res["undone"]:
        print("  未完成：")
        for c in res["undone"]:
            owner = c["owner"] or "（没人负责）"
            print(f"    · {c['item'] or '（空白检查项）'}　{owner}")

    bad = [p for p in res["problems"] if p["lv"] == "✘"]
    warn = [p for p in res["problems"] if p["lv"] == "⚠"]
    info = [p for p in res["problems"] if p["lv"] == "·"]
    print(f"\n六、数据检查：✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
    for p in res["problems"][:8]:
        who = f"{p['who']}　" if p["who"] else ""
        print(f"  {p['lv']} {p['where']}　{who}{p['what']}")
    if len(res["problems"]) > 8:
        print(f"  （还有 {len(res['problems']) - 8} 条，见「问题清单」）")
    if not res["problems"]:
        print("  没发现问题。")

    if bad:
        print("\n结论：不能结账，先把 ✘ 的 " + str(len(bad)) + " 条处理掉。")
    elif warn:
        print("\n结论：借贷是平的，可以做，但要先把 ⚠ 的 " + str(len(warn)) + " 条看一遍。")
    else:
        print("\n结论：可以结账。")


# ---------- Excel ----------

def _head(ws, row, head, fill, box, center):
    from openpyxl.styles import Font
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = Font(bold=True)
        c.fill = fill
        c.alignment = center
        c.border = box


def build_check_xlsx(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    green = PatternFill("solid", fgColor="E2EFDA")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")

    wb = Workbook()

    ws = wb.active
    ws.title = "平衡核对"
    ws["A1"] = "借贷平衡核对（差额超过容差就是不平）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["项目", "借方合计", "贷方合计", "差额（借－贷）", "结论", "怎么处理"]
    _head(ws, 3, head, head_fill, box, center)
    tips = {"open": "期初不平多半是上年结转带过来的，回头查上年期末",
            "period": "本期不平：先看有没有漏记的凭证、有没有把借贷填反",
            "end": "期末不平：期初、本期都对的话，检查各行期末余额是不是自己填的"}
    r = 4
    for key, label in (("open", "期初余额"), ("period", "本期发生额"), ("end", "期末余额")):
        b = res["bal"][key]
        vals = [label, float(b["d"]), float(b["c"]), float(b["diff"]), mark(b["ok"]), tips[key]]
        for j, val in enumerate(vals, 1):
            c = ws.cell(r, j, val)
            c.border = box
            if j in (2, 3, 4):
                c.number_format = "#,##0.00"
        if not b["ok"]:
            for j in range(1, 7):
                ws.cell(r, j).fill = red
        r += 1
    ws.cell(r + 1, 1, f"容差 {res['tol']} 元：差额在容差内按平处理（分位四舍五入）。").font = Font(size=10)
    for j, w in enumerate([14, 16, 16, 15, 7, 52], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("科目明细")
    head2 = ["行号", "科目编码", "科目名称", "类别", "期初借方", "期初贷方", "本期借方",
             "本期贷方", "期末借方", "期末贷方", "期末余额", "方向", "备注"]
    for j, h in enumerate(head2, 1):
        c = ws2.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
        c.border = box
    r = 2
    for e in res["tb"]:
        net = e["eb_d"] - e["eb_c"]
        note = []
        if e["cat"] is None:
            note.append("类别不认识")
        if abs(net - (e["ob_d"] - e["ob_c"] + e["pd_d"] - e["pd_c"])) > res["tol"]:
            note.append("期末对不上")
        want = wang_dir(e["name"])
        if want == "debit" and net < -res["tol"]:
            note.append("往来方向异常")
        elif want == "credit" and net > res["tol"]:
            note.append("往来方向异常")
        if e["cat"] in ("收入", "费用") and abs(net) > res["tol"]:
            note.append("损益未结转")
        vals = [e["row"], e["code"], e["name"], e["cat"] or e["cat_raw"] or "（空）",
                float(e["ob_d"]), float(e["ob_c"]), float(e["pd_d"]), float(e["pd_c"]),
                float(e["eb_d"]), float(e["eb_c"]),
                float(abs(net)), "借" if net > 0 else ("贷" if net < 0 else "平"),
                "、".join(note)]
        for j, val in enumerate(vals, 1):
            c = ws2.cell(r, j, val)
            c.border = box
            if j in (5, 6, 7, 8, 9, 10, 11):
                c.number_format = "#,##0.00"
        if note:
            for j in range(1, 14):
                ws2.cell(r, j).fill = yellow if "期末对不上" not in note else red
        r += 1
    for j, w in enumerate([6, 13, 22, 8, 13, 13, 13, 13, 13, 13, 13, 6, 22], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    ws2.freeze_panes = "C2"

    ws3 = wb.create_sheet("类别汇总")
    ws3.append(["类别", "科目数", "期末借方合计", "期末贷方合计", "余额", "余额怎么算"])
    _head(ws3, 1, ["类别", "科目数", "期末借方合计", "期末贷方合计", "余额", "余额怎么算"],
          head_fill, box, center)
    how = {"资产": "借 − 贷", "负债": "贷 − 借", "权益": "贷 − 借",
           "收入": "借 − 贷（结转后应为 0）", "费用": "借 − 贷（结转后应为 0）"}
    r = 2
    for c in CATS:
        v = res["cat"][c]
        for j, val in enumerate([c, v["n"], float(v["d"]), float(v["c"]), float(v["bal"]), how[c]], 1):
            cc = ws3.cell(r, j, val)
            cc.border = box
            if j in (3, 4, 5):
                cc.number_format = "#,##0.00"
        r += 1
    ws3.cell(r, 1, "资产 = 负债 + 权益").font = Font(bold=True)
    ws3.cell(r, 2, f"资产 {money(res['asset'])}　负债 {money(res['liab'])}　"
                   f"权益 {money(res['equity'])}　差 {money(res['gap'])}").font = Font(bold=True)
    ws3.cell(r + 1, 1, "结论").font = Font(bold=True)
    ws3.cell(r + 1, 2, mark(res["ident_ok"]))
    for j in range(1, 7):
        ws3.cell(r, j).fill = green if res["ident_ok"] else red
        ws3.cell(r, j).border = box
    for j, w in enumerate([14, 8, 16, 16, 16, 30], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w

    ws4 = wb.create_sheet("口径说明")
    ws4["A1"] = "这份检查怎么算的"
    ws4["A1"].font = Font(bold=True, size=12)
    notes = [
        ("借贷平衡", f"借方合计与贷方合计逐栏相加，差额绝对值超过容差 {res['tol']} 元就报 ✘"),
        ("期末余额", "同一个科目：期末借 − 期末贷，正数是借方余额，负数是贷方余额"),
        ("资产", "资产类科目期末（借 − 贷）相加；累计折旧这类贷方余额会自动减掉"),
        ("负债／权益", "负债类、权益类科目期末（贷 − 借）相加"),
        ("资产＝负债＋权益", f"资产 {money(res['asset'])}，负债 {money(res['liab'])}，权益 {money(res['equity'])}"),
        ("损益结转", "收入类、费用类期末余额应为 0；不为 0 就是没结转干净，月末结转后自动为 0"),
        ("往来方向", "应收、预付正常在借方；应付、预收正常在贷方；反了就是方向异常"),
        ("检查项完成率", f"{res['n_done']} ÷（{res['n_total']} − {res['n_na']} 不适用）"
                        + (f" = {res['rate'] * 100:.1f}%" if res["rate"] is not None else "")),
        ("口径", "只按试算平衡表和检查项表算，不读凭证、不连账套；实际结账以账套和主管会计确认为准"),
    ]
    for i, (k, val) in enumerate(notes, 3):
        ws4.cell(i, 1, k).font = Font(bold=True)
        ws4.cell(i, 2, val)
        ws4.cell(i, 1).border = box
        ws4.cell(i, 2).border = box
        ws4.cell(i, 2).alignment = Alignment(vertical="top", wrap_text=True)
    ws4.column_dimensions["A"].width = 16
    ws4.column_dimensions["B"].width = 88

    wb.save(str(out))


def build_issues_xlsx(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")

    wb = Workbook()
    ws = wb.active
    ws.title = "问题清单"
    head = ["级别", "位置", "对象", "问题", "怎么改"]
    _head(ws, 1, head, head_fill, box, center)
    for i, p in enumerate(res["problems"], 2):
        ws.append([p["lv"], p["where"], p["who"], p["what"], p["fix"]])
        fill = red if p["lv"] == "✘" else (yellow if p["lv"] == "⚠" else None)
        for j in range(1, len(head) + 1):
            ws.cell(i, j).border = box
            ws.cell(i, j).alignment = Alignment(vertical="top", wrap_text=True)
            if fill:
                ws.cell(i, j).fill = fill
    if not res["problems"]:
        ws.cell(2, 1, "·")
        ws.cell(2, 3, "汇总")
        ws.cell(2, 4, "没发现问题")
        ws.cell(2, 5, "借贷平、资产等于负债加权益、损益结转干净、往来方向正常")
    for j, w in enumerate([6, 7, 26, 58, 58], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("统计")
    ws2.append(["级别", "条数", "说明"])
    _head(ws2, 1, ["级别", "条数", "说明"], head_fill, box, center)
    lv_desc = {"✘": "必须改：不平、类别不认识、科目重复，这样不能结账",
               "⚠": "留意：能结，但要先核实",
               "·": "看一眼：不影响结账"}
    for i, lv in enumerate(("✘", "⚠", "·"), 2):
        n = sum(1 for p in res["problems"] if p["lv"] == lv)
        ws2.cell(i, 1, lv).border = box
        ws2.cell(i, 2, n).border = box
        ws2.cell(i, 3, lv_desc[lv]).border = box
    ws2.cell(5, 1, "合计").font = Font(bold=True)
    ws2.cell(5, 2, len(res["problems"])).font = Font(bold=True)
    ws2.cell(5, 3, "位置里的行号是原表行号，科目表和检查项表分开数").font = Font(bold=True)
    ws2.column_dimensions["A"].width = 8
    ws2.column_dimensions["B"].width = 8
    ws2.column_dimensions["C"].width = 52

    wb.save(str(out))


def build_summary_xlsx(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    green = PatternFill("solid", fgColor="E2EFDA")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")

    wb = Workbook()
    ws = wb.active
    ws.title = "总览"
    ws["A1"] = "月末结账检查·总览"
    ws["A1"].font = Font(bold=True, size=13)
    ws["A2"] = f"数据来源：{meta['tb_file']}（工作表「{meta['tb_sheet']}」）、" \
               f"{meta['chk_file']}（工作表「{meta['chk_sheet']}」）"
    ws["A2"].font = Font(size=10)

    rows = [
        ("科目数", len(res["tb"]), "试算平衡表里的科目行"),
        ("期初借方", float(res["bal"]["open"]["d"]), "全部科目期初借方相加"),
        ("期初贷方", float(res["bal"]["open"]["c"]), "全部科目期初贷方相加"),
        ("期初差额", float(res["bal"]["open"]["diff"]), "应为 0"),
        ("本期借方", float(res["bal"]["period"]["d"]), "本期发生额借方相加"),
        ("本期贷方", float(res["bal"]["period"]["c"]), "本期发生额贷方相加"),
        ("本期差额", float(res["bal"]["period"]["diff"]), "应为 0"),
        ("期末借方", float(res["bal"]["end"]["d"]), "期末余额借方相加"),
        ("期末贷方", float(res["bal"]["end"]["c"]), "期末余额贷方相加"),
        ("期末差额", float(res["bal"]["end"]["diff"]), "应为 0"),
        ("资产合计", float(res["asset"]), "资产类期末（借 − 贷）"),
        ("负债合计", float(res["liab"]), "负债类期末（贷 − 借）"),
        ("权益合计", float(res["equity"]), "权益类期末（贷 − 借）"),
        ("负债＋权益", float(q(res["liab"] + res["equity"])), "负债合计 + 权益合计"),
        ("资产－（负债＋权益）", float(res["gap"]), "应为 0"),
        ("损益期末余额", float(res["pl_total"]), "收入、费用类结转后应为 0"),
        ("往来方向异常", len(res["wang"]), "应收/预付在贷方、应付/预收在借方"),
        ("检查项总数", res["n_total"], "检查项表里的行数"),
        ("已完成", res["n_done"], "状态 = 已完成"),
        ("未完成", res["n_undone"], "状态 = 未完成"),
        ("不适用", res["n_na"], "状态 = 不适用，不进完成率分母"),
        ("完成率", None if res["rate"] is None else float(res["rate"] * 100), "已完成 ÷（总数 − 不适用）"),
        ("问题条数", len(res["problems"]), "✘ + ⚠ + ·"),
    ]
    ws.append([])
    ws.append(["项目", "数值", "说明"])
    _head(ws, 4, ["项目", "数值", "说明"], head_fill, box, center)
    r = 5
    for k, v, note in rows:
        ws.cell(r, 1, k).border = box
        c = ws.cell(r, 2, v)
        c.border = box
        if k == "完成率":
            c.number_format = "0.0"
        elif isinstance(v, float):
            c.number_format = "#,##0.00"
        ws.cell(r, 3, note).border = box
        ws.cell(r, 1).font = Font(bold=(k in ("资产合计", "期末差额", "完成率")))
        r += 1
    for j, w in enumerate([22, 18, 46], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("检查项")
    head = ["行号", "检查项", "状态", "负责人", "备注", "问题"]
    _head(ws2, 1, head, head_fill, box, center)
    r = 2
    for c in res["chk"]:
        problem = []
        if not c["item"]:
            problem.append("检查项名称空着")
        if c["status"] is None:
            problem.append(f"状态不认识：{c['status_raw'] or '（空）'}")
        if c["status"] == "未完成" and not c["owner"]:
            problem.append("没有负责人")
        vals = [c["row"], c["item"], c["status"] or c["status_raw"] or "（空）",
                c["owner"], c["note"], "、".join(problem)]
        for j, val in enumerate(vals, 1):
            cc = ws2.cell(r, j, val)
            cc.border = box
        if c["status"] == "未完成":
            for j in range(1, 7):
                ws2.cell(r, j).fill = red
        elif c["status"] is None:
            for j in range(1, 7):
                ws2.cell(r, j).fill = red
        r += 1
    tr = r
    ws2.cell(tr, 1, "合计").font = Font(bold=True)
    ws2.cell(tr, 2, f"{res['n_total']} 项，已完成 {res['n_done']}，未完成 {res['n_undone']}，"
                    f"不适用 {res['n_na']}").font = Font(bold=True)
    if res["rate"] is not None:
        ws2.cell(tr, 3, f"完成率 {res['rate'] * 100:.1f}%").font = Font(bold=True)
    for j in range(1, 7):
        ws2.cell(tr, j).fill = green
        ws2.cell(tr, j).border = box
    for j, w in enumerate([6, 26, 12, 10, 26, 26], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    ws3 = wb.create_sheet("结论")
    bad = [p for p in res["problems"] if p["lv"] == "✘"]
    warn = [p for p in res["problems"] if p["lv"] == "⚠"]
    if bad:
        verdict = "不能结账，先把 ✘ 的问题处理掉。"
    elif warn:
        verdict = "借贷是平的，可以先结，但 ⚠ 的问题要逐条看。"
    else:
        verdict = "可以结账。"
    ws3["A1"] = f"结论：{verdict}"
    ws3["A1"].font = Font(bold=True, size=13)
    ws3["A2"] = f"✘ {len(bad)} 条，⚠ {len(warn)} 条，" \
                f"检查项完成率 " + (f"{res['rate'] * 100:.1f}%" if res["rate"] is not None else "—")
    ws3["A2"].font = Font(size=11)
    r = 4
    ws3.cell(r, 1, "必须先处理的（✘）").font = Font(bold=True)
    r += 1
    if bad:
        for p in bad:
            ws3.cell(r, 1, p["what"]).alignment = Alignment(vertical="top", wrap_text=True)
            ws3.cell(r, 2, p["fix"]).alignment = Alignment(vertical="top", wrap_text=True)
            ws3.cell(r, 1).fill = red
            r += 1
    else:
        ws3.cell(r, 1, "没有。")
        r += 1
    r += 1
    ws3.cell(r, 1, "结账前建议核对（⚠）").font = Font(bold=True)
    r += 1
    if warn:
        for p in warn:
            ws3.cell(r, 1, p["what"]).alignment = Alignment(vertical="top", wrap_text=True)
            ws3.cell(r, 2, p["fix"]).alignment = Alignment(vertical="top", wrap_text=True)
            r += 1
    else:
        ws3.cell(r, 1, "没有。")
        r += 1
    ws3.column_dimensions["A"].width = 72
    ws3.column_dimensions["B"].width = 72

    wb.save(str(out))


# ---------- 命令 ----------

def load_tb(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    sheets = open_book(f, a.sheet)
    if a.sheet:
        name, rows = sheets[0]
    else:
        best = (-1, None)
        for nm, rs in sheets:
            h, _ = find_header(rs, TB_ALIASES, TB_ORDER, ("code", "name"))
            sc = 100 if h is not None else -1
            if sc > best[0]:
                best = (sc, (nm, rs))
        if best[0] < 0:
            raise hk.UserError("没找到试算平衡表：表头里要有「科目编码」「科目名称」")
        name, rows = best[1]
    hrow, cols = find_header(rows, TB_ALIASES, TB_ORDER, ("code", "name"))
    if hrow is None:
        raise hk.UserError(f"「{name}」里没找到试算平衡表头：需要「科目编码」「科目名称」，"
                           "表头放在前几行，别合并单元格")
    tb = parse_tb(rows, hrow, cols)
    if not tb:
        raise hk.UserError(f"「{name}」里只有表头，没有科目；先跑 sample 看看表该怎么填")
    return f, name, tb, cols


def load_chk(a):
    f = hk.need_file(a.chk, ".xlsx", ".xlsm", ".csv")
    sheets = open_book(f, a.sheet_chk)
    if a.sheet_chk:
        name, rows = sheets[0]
    else:
        best = (-1, None)
        for nm, rs in sheets:
            h, _ = find_header(rs, CHK_ALIASES, CHK_ORDER, ("item", "status"))
            sc = 100 if h is not None else -1
            if sc > best[0]:
                best = (sc, (nm, rs))
        if best[0] < 0:
            raise hk.UserError("没找到检查项表：表头里要有「检查项」「状态」")
        name, rows = best[1]
    hrow, cols = find_header(rows, CHK_ALIASES, CHK_ORDER, ("item", "status"))
    if hrow is None:
        raise hk.UserError(f"「{name}」里没找到检查项表头：需要「检查项」「状态」")
    chk = parse_chk(rows, hrow, cols)
    if not chk:
        raise hk.UserError(f"「{name}」里只有表头，没有检查项；先跑 sample 看看表该怎么填")
    return f, name, chk, cols


def parse_tol(a):
    try:
        tol = Decimal(str(a.tol))
    except (InvalidOperation, ValueError):
        raise hk.UserError(f"--tol 要写数字（比如 0.01）：{a.tol}")
    if tol < 0:
        raise hk.UserError("--tol 不能是负数")
    return tol


def cmd_closecheck(a):
    tol = parse_tol(a)
    tf, ts, tb, tcols = load_tb(a)
    cf, cs, chk, ccols = load_chk(a)
    res = analyze(tb, chk, tol)

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls1 = hk.new_path(out_dir / "结账检查表.xlsx")
    xls2 = hk.new_path(out_dir / "问题清单.xlsx")
    xls3 = hk.new_path(out_dir / "汇总.xlsx")
    meta = {"tb_file": tf.name, "tb_sheet": ts, "chk_file": cf.name, "chk_sheet": cs}
    build_check_xlsx(xls1, res, meta)
    build_issues_xlsx(xls2, res, meta)
    build_summary_xlsx(xls3, res, meta)

    print(f"读表：{tf.name}（工作表「{ts}」）{len(tb)} 个科目；"
          f"{cf.name}（工作表「{cs}」）{len(chk)} 个检查项")
    print("试算平衡表认出 " + str(len(tcols)) + " 列：" +
          "、".join(TB_NAME[r] for r in TB_ORDER if r in tcols))
    print("检查项表认出 " + str(len(ccols)) + " 列：" +
          "、".join(CHK_NAME[r] for r in CHK_ORDER if r in ccols) + "\n")
    build_summary(res)
    print("\n已生成：")
    print(f"  {xls1}")
    print("    平衡核对 + 科目明细 + 类别汇总 + 口径说明")
    print(f"  {xls2}")
    print("    问题清单 + 统计（✘ 必须改、⚠ 留意、· 看一眼）")
    print(f"  {xls3}")
    print("    总览 + 检查项 + 结论")
    print("\n改过表之后重新跑，同名文件不覆盖，会自动加 _2。")
    return 0


def check_file(a):
    tol = parse_tol(a)
    tf, ts, tb, _ = load_tb(a)
    cf, cs, chk, _ = load_chk(a)
    res = analyze(tb, chk, tol)
    p = res["problems"]
    bad = [x for x in p if x["lv"] == "✘"]
    warn = [x for x in p if x["lv"] == "⚠"]
    info = [x for x in p if x["lv"] == "·"]
    print(f"检查：{tf.name}（工作表「{ts}」）{len(tb)} 个科目；"
          f"{cf.name}（工作表「{cs}」）{len(chk)} 个检查项")
    print(f"✘ {len(bad)} 条　⚠ {len(warn)} 条　· {len(info)} 条，共 {len(p)} 条\n")
    for x in p:
        who = f"{x['who']}：" if x["who"] else ""
        print(f"  {x['lv']} {x['where']}　{who}{x['what']}")
        print(f"      → {x['fix']}")
    if not p:
        print("  没发现问题。")
    print(f"\n汇总：期初差 {money(res['bal']['open']['diff'])}　本期差 {money(res['bal']['period']['diff'])}　"
          f"期末差 {money(res['bal']['end']['diff'])}　资产 {money(res['asset'])}　"
          f"负债＋权益 {money(q(res['liab'] + res['equity']))}　差 {money(res['gap'])}　"
          f"检查项完成率 " + (f"{res['rate'] * 100:.1f}%" if res["rate"] is not None else "—"))
    return 0


def cmd_check(a):
    if getattr(a, "file", None):
        if not getattr(a, "chk", None):
            raise hk.UserError("带文件体检要同时给两张表：check 试算平衡表.xlsx 检查项.xlsx")
        return check_file(a)
    print("内置例子自检（月末结账检查）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    D = Decimal

    def T(row, code, name, cat, ob_d=0, ob_c=0, pd_d=0, pd_c=0, eb_d=0, eb_c=0):
        return {"row": row, "code": code, "name": name, "cat_raw": cat,
                "cat": norm_cat(cat), "ob_d": D(str(ob_d)), "ob_c": D(str(ob_c)),
                "pd_d": D(str(pd_d)), "pd_c": D(str(pd_c)),
                "eb_d": D(str(eb_d)), "eb_c": D(str(eb_c)), "bad": []}

    def C(row, item, status, owner="", note=""):
        return {"row": row, "item": item, "status_raw": status,
                "status": norm_status(status), "owner": owner, "note": note}

    base = [
        T(3, "1001", "库存现金", "资产", 10000, 0, 5000, 3000, 12000, 0),
        T(4, "1122", "应收账款", "资产", 20000, 0, 3000, 0, 23000, 0),
        T(5, "1405", "库存商品", "资产", 15000, 0, 0, 8000, 7000, 0),
        T(6, "2202", "应付账款", "负债", 0, 25000, 3000, 0, 0, 22000),
        T(7, "4001", "实收资本", "权益", 0, 20000, 0, 0, 0, 20000),
        T(8, "6001", "主营业务收入", "收入", 0, 0, 8000, 8000, 0, 0),
        T(9, "6401", "主营业务成本", "费用", 0, 0, 8000, 8000, 0, 0),
        T(10, "4103", "本年利润", "权益", 0, 0, 8000, 8000, 0, 0),
    ]
    chk = [
        C(3, "现金盘点", "已完成", "张会计"),
        C(4, "银行对账", "未完成", "李出纳"),
        C(5, "往来核对", "已完成"),
        C(6, "存货盘点", "不适用"),
    ]
    r = analyze(base, chk, D("0.01"))

    print("\n例子 1：8 个科目、借贷都平，资产 42,000 = 负债 22,000 + 权益 20,000")
    ok(r["bal"]["open"]["d"] == D("45000") and r["bal"]["open"]["diff"] == 0,
       f"期初借 10,000+20,000+15,000 = {money(r['bal']['open']['d'])}，"
       f"贷 25,000+20,000 = {money(r['bal']['open']['c'])}，平")
    ok(r["bal"]["period"]["d"] == D("35000") and r["bal"]["period"]["diff"] == 0,
       f"本期借 {money(r['bal']['period']['d'])} = 贷 {money(r['bal']['period']['c'])}，平")
    ok(r["bal"]["end"]["d"] == D("42000") and r["bal"]["end"]["diff"] == 0,
       f"期末借 12,000+23,000+7,000 = {money(r['bal']['end']['d'])}，"
       f"贷 22,000+20,000 = {money(r['bal']['end']['c'])}，平")
    ok(r["asset"] == D("42000.00") and r["liab"] == D("22000.00") and r["equity"] == D("20000.00"),
       f"资产 {money(r['asset'])}、负债 {money(r['liab'])}、权益 {money(r['equity'])}")
    ok(r["gap"] == 0 and r["ident_ok"], "资产 = 负债 + 权益，差 0.00")
    ok(r["pl_total"] == 0 and not r["unclosed"], "收入、费用期末都是 0 → 已结转")
    ok(r["rate"] is not None and abs(r["rate"] - D("2") / D("3")) < D("0.0001"),
       f"完成率 = 2 ÷（4 − 1）= {r['rate'] * 100:.1f}%（应 66.7%）")
    ok(r["n_undone"] == 1 and r["undone"][0]["item"] == "银行对账", "未完成 1 项：银行对账")
    ok(any(p["lv"] == "·" and "没写负责人" in p["what"] for p in r["problems"]),
       "已完成的往来核对没写负责人 → · 看一眼")

    print("\n例子 2：期末借方多 500")
    bad = [dict(x) for x in base]
    bad[0] = dict(bad[0])
    bad[0]["eb_d"] = D("12500")
    r2 = analyze(bad, chk, D("0.01"))
    ok(any(p["lv"] == "✘" and "期末余额借贷不平" in p["what"] for p in r2["problems"]),
       "期末借 42,500 ≠ 贷 42,000 → ✘ 借贷不平")
    ok(r2["bal"]["end"]["diff"] == D("500.00"), f"差额 500.00（实际 {money(r2['bal']['end']['diff'])}）")
    ok(r2["gap"] == D("500.00") and not r2["ident_ok"], "资产 42,500 比负债＋权益多 500 → ✘")

    print("\n例子 3：管理费用 1,200 没结转（银行付了，期末没转本年利润）")
    cash = dict(base[0])
    cash["pd_c"] = D("4200")
    cash["eb_d"] = D("10800")
    r3 = analyze([cash] + base[1:] + [T(11, "6602", "管理费用", "费用", 0, 0, 1200, 0, 1200, 0)],
                 chk, D("0.01"))
    ok(any(p["lv"] == "⚠" and "没结转" in p["what"] and "1,200.00" in p["what"] for p in r3["problems"]),
       "费用类期末 1,200 → ⚠ 没结转")
    ok(r3["pl_total"] == D("1200.00"), f"损益期末余额合计 1,200.00（实际 {money(r3['pl_total'])}）")
    ok(r3["bal"]["period"]["diff"] == 0 and r3["bal"]["end"]["diff"] == 0,
       "这一笔借贷是平的：本期、期末差额都是 0.00")
    ok(r3["gap"] == D("-1200.00") and not r3["ident_ok"],
       f"但资产 40,800 比负债＋权益少 1,200 → ✘ 两边不等（差 {money(r3['gap'])}）")

    print("\n例子 4：往来科目余额方向异常")
    r4 = analyze([
        T(3, "1122", "应收账款", "资产", 2000, 0, 0, 2800, 0, 800),
        T(6, "2202", "应付账款", "负债", 0, 2000, 2800, 0, 800, 0),
    ], chk, D("0.01"))
    ok(any(p["lv"] == "⚠" and "应收账款" in p["who"] and "贷方余额" in p["what"] for p in r4["problems"]),
       "应收账款期末贷方 800 → ⚠ 方向异常")
    ok(len(r4["wang"]) == 2, "应收贷方、应付借方各记 1 笔，共 2 笔")

    print("\n例子 5：科目编码重复、类别不认识")
    r5 = analyze(base + [T(12, "1001", "库存现金", "资产", 0, 0, 0, 0, 0, 0),
                         T(13, "6603", "财务费用", "损益类", 0, 0, 100, 100, 0, 0)], chk, D("0.01"))
    ok(any(p["lv"] == "✘" and "科目编码重复" in p["what"] for p in r5["problems"]), "两个 1001 → ✘ 重复")
    ok(any(p["lv"] == "✘" and "类别不认识" in p["what"] and "损益类" in p["what"] for p in r5["problems"]),
       "类别「损益类」→ ✘ 不认识")

    print("\n例子 6：检查项状态不认识、缺负责人、名称空着")
    r6 = analyze(base, [
        C(3, "现金盘点", "已完成", "张会计"),
        C(4, "银行对账", "未完成"),
        C(5, "税费核对", "进行中", "张会计"),
        C(6, "", "未完成", "周出纳"),
    ], D("0.01"))
    ok(any(p["lv"] == "⚠" and "状态不认识" in p["what"] and "进行中" in p["what"] for p in r6["problems"]),
       "状态「进行中」→ ⚠ 不认识")
    ok(any(p["lv"] == "⚠" and "没有负责人" in p["what"] for p in r6["problems"]),
       "未完成又没负责人 → ⚠")
    ok(any(p["lv"] == "✘" and "名称空着" in p["what"] for p in r6["problems"]),
       "检查项名称为空 → ✘")
    ok(r6["n_total"] == 4 and r6["n_done"] == 1 and r6["n_undone"] == 2 and r6["n_bad"] == 1,
       f"4 项：完成 1、未完成 2、不认识 1（实际 {r6['n_done']}/{r6['n_undone']}/{r6['n_bad']}）")
    ok(abs(r6["rate"] - D("0.25")) < D("0.0001"),
       f"完成率 = 1 ÷ 4 = {r6['rate'] * 100:.1f}%（应 25.0%）")

    print("\n例子 7：容差")
    r7 = analyze(base, chk, D("0.01"))
    ok(abs(r7["bal"]["end"]["diff"]) <= D("0.01"), "差额 0.00 在容差内 → 平")
    bad7 = [dict(x) for x in base]
    bad7[0] = dict(bad7[0])
    bad7[0]["eb_d"] = D("12000.02")
    r7b = analyze(bad7, chk, D("0.01"))
    ok(any(p["lv"] == "✘" and "借贷不平" in p["what"] for p in r7b["problems"]), "差 0.02 超过容差 → ✘")
    r7c = analyze(bad7, chk, D("0.05"))
    ok(not any(p["lv"] == "✘" and "借贷不平" in p["what"] for p in r7c["problems"]),
       "容差改成 0.05，同样的差不报")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：借贷三栏、资产＝负债＋权益、损益结转、往来方向、科目重复、"
          "类别不认识、检查项完成率、状态不认识、容差都对。")
    return 0


TB_SAMPLE = [
    # (编码, 名称, 类别, 期初借, 期初贷, 本期借, 本期贷, 期末借, 期末贷)
    ("1001", "库存现金", "资产", 50000, 0, 30000, 20000, 60000, 0),
    ("1002", "银行存款", "资产", 700000, 0, 295000, 400000, 595000, 0),
    ("1122", "应收账款", "资产", 300000, 0, 260000, 180000, 380000, 0),
    ("112201", "应收账款—北岭商贸", "资产", 20000, 0, 0, 25000, 0, 5000),
    ("1123", "预付账款", "资产", 80000, 0, 40000, 0, 120000, 0),
    ("1405", "库存商品", "资产", 400000, 0, 150000, 130000, 420000, 0),
    ("1601", "固定资产", "资产", 600000, 0, 0, 0, 600000, 0),
    ("1602", "累计折旧", "资产", 0, 100000, 0, 10000, 0, 110000),
    ("2202", "应付账款", "负债", 0, 350000, 200000, 150000, 0, 300000),
    ("220201", "应付账款—南岭", "负债", 0, 20000, 20000, 0, 0, 0),
    ("2203", "预收账款", "负债", 0, 120000, 30000, 50000, 0, 140000),
    ("2211", "应付职工薪酬", "负债", 0, 60000, 60000, 80000, 0, 80000),
    ("2221", "应交税费", "负债", 0, 40000, 40000, 30000, 0, 30000),
    ("4001", "实收资本", "权益", 0, 1400000, 0, 0, 0, 1400000),
    ("4103", "本年利润", "权益", 0, 0, 265000, 330000, 0, 65000),
    ("4104", "利润分配", "权益", 0, 60000, 0, 0, 0, 60000),
    ("6001", "主营业务收入", "收入", 0, 0, 330000, 330000, 0, 0),
    ("6401", "主营业务成本", "费用", 0, 0, 130000, 130000, 0, 0),
    ("6403", "税金及附加", "费用", 0, 0, 30000, 30000, 0, 0),
    ("6602", "管理费用", "费用", 0, 0, 110000, 95000, 15000, 0),
    ("6603", "财务费用", "损益类", 0, 0, 10000, 10000, 0, 0),
    ("1001", "库存现金（重复行）", "资产", 0, 0, 0, 0, 0, 0),
]

CHK_SAMPLE = [
    ("现金盘点", "已完成", "张会计", ""),
    ("银行存款对账", "已完成", "张会计", ""),
    ("往来款核对", "未完成", "李出纳", ""),
    ("存货盘点", "未完成", "", "故意留问题：没人负责"),
    ("固定资产盘点", "已完成", "王主管", ""),
    ("工资计提核对", "不适用", "", "本月无计提"),
    ("税费申报核对", "进行中", "张会计", "故意留问题：状态不在枚举里"),
    ("收入成本结转核对", "未完成", "李出纳", "故意留问题：管理费用 15,000 没结转"),
    ("", "未完成", "周出纳", "故意留问题：检查项名称为空"),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out_dir = Path(a.out).expanduser() if a.out else Path.cwd()
    if out_dir.suffix.lower() == ".xlsx":
        out_dir = out_dir.parent
    out_dir.mkdir(parents=True, exist_ok=True)
    f1 = hk.new_path(out_dir / "试算平衡表.xlsx")
    f2 = hk.new_path(out_dir / "检查项.xlsx")

    head_fill = PatternFill("solid", fgColor="DCE6F1")

    wb = Workbook()
    ws = wb.active
    ws.title = "试算平衡"
    ws["A1"] = "试算平衡表（示例，科目和金额是编的，借贷是平的）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["科目编码", "科目名称", "类别", "期初借方", "期初贷方", "本期借方",
            "本期贷方", "期末借方", "期末贷方"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(TB_SAMPLE, 4):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            if j >= 4:
                c.number_format = "#,##0.00"
    for j, w in enumerate([12, 24, 8, 14, 14, 14, 14, 14, 14], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C4"

    ws2 = wb.create_sheet("说明")
    ws2["A1"] = "这份示例故意留了这些情况"
    ws2["A1"].font = Font(bold=True, size=12)
    lines = [
        "22 行、21 个不同科目编码；期初、本期、期末三栏借贷都是平的（各 2,150,000 / 2,000,000 / 2,190,000）。",
        "资产 2,060,000，负债 550,000，权益 1,525,000：负债＋权益 2,075,000，比资产多 15,000。",
        "原因：管理费用 15,000 没结转（费用类期末还有借方余额），结转完两边就相等。",
        "往来方向异常：应收账款—北岭商贸 期末贷方 5,000（客户多付，正常应在借方）。",
        "类别不认识：财务费用写成「损益类」（只认 资产/负债/权益/收入/费用）。",
        "科目编码重复：最后一行又写了一次 1001（金额全 0）。",
        "检查项表里：1 项没人负责、1 项状态写「进行中」、1 行检查项名称为空。",
        "跑 closecheck 试算平衡表.xlsx 检查项.xlsx 看结果。",
    ]
    for i, t in enumerate(lines, 3):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 92
    wb.save(str(f1))

    wb2 = Workbook()
    ws = wb2.active
    ws.title = "检查项"
    ws["A1"] = "月末结账检查项（示例）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["检查项", "状态", "负责人", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(CHK_SAMPLE, 4):
        for j, v in enumerate(row, 1):
            ws.cell(i, j, v)
    for j, w in enumerate([26, 10, 10, 44], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    wb2.save(str(f2))

    print(f"已存：{f1}（试算平衡 22 行 + 说明）")
    print(f"已存：{f2}（检查项 9 项）")
    print("故意留的：管理费用 15,000 没结转、应收—北岭贷方 5,000、财务费用类别写「损益类」、"
          "1001 重复一行、检查项 1 项没人负责 1 项状态「进行中」1 行名称空着。")
    print("\n接着跑：closecheck 试算平衡表.xlsx 检查项.xlsx")
    print("　　　　check 试算平衡表.xlsx 检查项.xlsx　（只看问题）")
    print("　　　　check　（内置例子自检）")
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
        from decimal import Decimal as _D
        if _D("0.1") + _D("0.2") != _D("0.3"):
            ok = False
            print("Decimal 算得不对，Python 环境有问题")
    except Exception:  # noqa: BLE001
        ok = False
        print("标准库 decimal 用不了")
    print("只用 openpyxl 和标准库，不需要 pandas、numpy。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="zw.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("closecheck", help="核对借贷平衡、资产＝负债＋权益、损益结转、检查项，出三份表")
    c.add_argument("file", help="试算平衡表（xlsx/csv）")
    c.add_argument("chk", help="检查项表（xlsx/csv）")
    c.add_argument("--sheet", help="试算平衡表在 Excel 的第几张表")
    c.add_argument("--sheet-chk", help="检查项表在 Excel 的第几张表")
    c.add_argument("--tol", default="0.01", help="借贷差额容差，默认 0.01 元")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="不带文件时自检算法；带两张表时检查这批账")
    c.add_argument("file", nargs="?", help="试算平衡表（可省）")
    c.add_argument("chk", nargs="?", help="检查项表（带文件体检时必填）")
    c.add_argument("--sheet", help="试算平衡表在 Excel 的第几张表")
    c.add_argument("--sheet-chk", help="检查项表在 Excel 的第几张表")
    c.add_argument("--tol", default="0.01", help="借贷差额容差，默认 0.01 元")

    c = s.add_parser("sample", help="造示例：试算平衡表 22 行 + 检查项 9 项")
    c.add_argument("--out", help="存到哪个文件或哪个目录")
    return hk.run(p, {"closecheck": cmd_closecheck, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
