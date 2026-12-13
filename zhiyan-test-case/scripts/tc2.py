"""测试用例与执行：读用例表（模块、功能、用例编号、前置条件、步骤、预期结果、优先级 P0–P3）
和执行记录（轮次、用例编号、结果 通过/失败/阻塞/未执行、执行人、缺陷号），算各模块用例数、
执行率、通过率、失败率、阻塞数、P0 通过率、缺陷密度（关联缺陷数 ÷ 用例数）、未执行和阻塞清单，
按轮次对比通过率变化；出用例台账 Excel（用例、执行统计、按模块、缺陷关联、未执行清单）
和测试报告 Markdown。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import re
import sys
import unicodedata
from datetime import date
from pathlib import Path

import hk_route as hk

DISCLAIM = ("测试报告只按表里的用例和执行记录算：通过率不等于质量好，缺陷密度也和缺陷严重度无关；"
            "能不能上线还要看需求变更、缺陷等级和回归结果。")

P_ORDER = ["P0", "P1", "P2", "P3"]
STATUS_ORDER = {"通过": 0, "失败": 1, "阻塞": 2, "未执行": 3}
STATUS_FILL = {"通过": "C6EFCE", "失败": "FFC7CE", "阻塞": "FFEB9C", "未执行": "EDEDED"}
CN_NUM = {"一": 1, "二": 2, "两": 2, "三": 3, "四": 4, "五": 5,
          "六": 6, "七": 7, "八": 8, "九": 9, "十": 10}

C_ALIASES = {
    "module": ("模块", "模块名称", "所属模块", "业务模块", "功能模块", "子系统", "系统"),
    "func": ("功能", "功能点", "功能名称", "子模块", "功能描述", "用例标题", "标题", "测试项"),
    "cid": ("用例编号", "用例id", "编号", "案例编号", "测试用例编号", "用例号", "用例编码", "用例"),
    "pre": ("前置条件", "前置", "前提条件", "预置条件", "初始条件"),
    "steps": ("步骤", "测试步骤", "操作步骤", "执行步骤", "用例步骤", "操作"),
    "expect": ("预期结果", "预期", "期望结果", "预期输出", "期望"),
    "pri": ("优先级", "级别", "重要级别", "等级", "优先级别", "用例等级", "重要程度"),
    "note": ("备注", "说明", "设计人", "编写人", "用例说明"),
}

E_ALIASES = {
    "round": ("轮次", "轮次号", "第几轮", "执行轮次", "测试轮次", "版本", "迭代"),
    "cid": ("用例编号", "用例id", "编号", "案例编号", "测试用例编号", "用例号", "用例"),
    "result": ("结果", "执行结果", "测试结果", "状态", "执行状态", "测试状态"),
    "by": ("执行人", "测试人", "人员", "负责人", "执行者", "操作人"),
    "bug": ("缺陷号", "缺陷编号", "关联缺陷", "bug号", "bug", "缺陷id", "缺陷", "问题单号"),
    "reason": ("备注", "原因", "阻塞原因", "说明", "未执行原因", "情况"),
}

C_ORDER = ["module", "func", "cid", "pre", "steps", "expect", "pri", "note"]
E_ORDER = ["round", "cid", "result", "by", "bug", "reason"]

ROLE_NAME = {
    "module": "模块", "func": "功能", "cid": "用例编号", "pre": "前置条件", "steps": "步骤",
    "expect": "预期结果", "pri": "优先级", "note": "备注",
    "round": "轮次", "result": "结果", "by": "执行人", "bug": "缺陷号", "reason": "原因",
}

EXCLUDE = ("序号", "合计", "小计", "总计")

NOTRUN_WORDS = ("未执行", "未测", "未运行", "未开始", "待执行", "待测", "跳过", "skip", "notrun", "n/a")
BLOCK_WORDS = ("阻塞", "挂起", "堵塞", "block", "无法执行", "环境不可用")
FAIL_WORDS = ("失败", "不通过", "未通过", "不成功", "不符合", "错误", "有缺陷", "fail", "ng")
PASS_WORDS = ("通过", "成功", "符合", "正常", "pass", "ok", "yes")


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


def find_header(rows, aliases, order):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        if not r:
            continue
        cols = detect_columns(r, aliases, order)
        if len(cols) > best[0]:
            best = (len(cols), i, cols)
    return best[1], best[2]


def read_sheets(f, sheet=None):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet")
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
        for n in names:
            rows = [list(r) for r in wb[n].iter_rows(values_only=True)]
            out.append((n, rows[:20000]))
        return out
    finally:
        wb.close()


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
        print("  ".join(pad(v, widths[i], right=(i > 0 and re.fullmatch(r"-?[\d,.]+(?:%|pp)?", str(v))))
                       for i, v in enumerate(r)))


def pct(x):
    return f"{x * 100:.1f}%" if x is not None else "—"


# ---------- 认值 ----------

def parse_pri(v):
    s = str(v or "").strip().upper().replace(" ", "")
    if not s:
        return None
    m = re.fullmatch(r"P?([0-3])(?:[^\d]*)?", s)
    return f"P{m.group(1)}" if m else None


def parse_result(v):
    s = norm(str(v or ""))
    if not s:
        return None
    for w in NOTRUN_WORDS:
        if w in s:
            return "未执行"
    for w in BLOCK_WORDS:
        if w in s:
            return "阻塞"
    for w in FAIL_WORDS:
        if w in s:
            return "失败"
    for w in PASS_WORDS:
        if w in s:
            return "通过"
    return None


def cn2int(t):
    """十一 / 二十三 / 二 这种简单的中文数字"""
    if "十" not in t:
        return CN_NUM.get(t[0]) if t else None
    head, _, tail = t.partition("十")
    tens = CN_NUM.get(head) if head else 1
    ones = CN_NUM.get(tail) if tail else 0
    if tens is None or ones is None:
        return None
    return tens * 10 + ones


def parse_round(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return int(v)
    s = str(v).strip()
    if not s:
        return None
    m = re.search(r"\d+", s)
    if m:
        return int(m.group())
    m = re.search(r"[一二两三四五六七八九十]+", s)
    return cn2int(m.group()) if m else None


def round_label(v, num):
    s = str(v or "").strip()
    if s:
        return s
    return f"第 {num} 轮" if num is not None else "未标轮次"


def ckey(v):
    return re.sub(r"\s+", "", str(v or "")).upper()


def split_bugs(v):
    s = str(v or "").strip()
    if not s or norm(s) in ("无", "-", "na", "n/a", "none", "没有"):
        return []
    return [x for x in re.split(r"[,，、;；/|\s]+", s) if x]


# ---------- 解析 ----------

def parse_cases(rows, hrow, cols):
    out = []
    for ri in range(hrow + 1, len(rows)):
        r = rows[ri] or []

        def cell(role):
            i = cols.get(role)
            return r[i] if i is not None and i < len(r) else None

        if not any(str(x or "").strip() for x in r):
            continue
        raw_id = str(cell("cid") or "").strip()
        if not raw_id and not str(cell("steps") or "").strip():
            continue
        out.append({
            "row": ri + 1, "key": ckey(raw_id), "raw_id": raw_id,
            "module": str(cell("module") or "").strip(),
            "func": str(cell("func") or "").strip(),
            "pre": str(cell("pre") or "").strip(),
            "steps": str(cell("steps") or "").strip(),
            "expect": str(cell("expect") or "").strip(),
            "raw_pri": str(cell("pri") or "").strip(),
            "pri": parse_pri(cell("pri")),
            "note": str(cell("note") or "").strip(),
            "execs": [], "status": "未执行", "latest": None,
        })
    return out


def parse_execs(rows, hrow, cols):
    out = []
    for ri in range(hrow + 1, len(rows)):
        r = rows[ri] or []

        def cell(role):
            i = cols.get(role)
            return r[i] if i is not None and i < len(r) else None

        if not any(str(x or "").strip() for x in r):
            continue
        raw_id = str(cell("cid") or "").strip()
        raw_res = str(cell("result") or "").strip()
        if not raw_id and not raw_res:
            continue
        rn = parse_round(cell("round"))
        out.append({
            "row": ri + 1, "key": ckey(raw_id), "raw_id": raw_id,
            "round": rn, "round_label": round_label(cell("round"), rn),
            "raw_result": raw_res, "result": parse_result(cell("result")),
            "by": str(cell("by") or "").strip(),
            "bug": str(cell("bug") or "").strip(), "bugs": split_bugs(cell("bug")),
            "reason": str(cell("reason") or "").strip(),
            "case": None,
        })
    return out


def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    sheets = read_sheets(f, getattr(a, "sheet", None))

    best = None
    for name, rows in sheets:
        hrow, cols = find_header(rows, C_ALIASES, C_ORDER)
        if hrow is None or "cid" not in cols:
            continue
        score = (len(cols) + 3 * ("cid" in cols) + 2 * ("module" in cols) + 2 * ("pri" in cols)
                 + 2 * ("steps" in cols or "expect" in cols))
        if best is None or score > best[0]:
            best = (score, name, rows, hrow, cols)
    if best is None:
        raise hk.UserError("没认出用例表：表头要有「用例编号」，再写模块、功能、步骤、预期结果、优先级")
    _, sheet, rows, hrow, cols = best
    cases = parse_cases(rows, hrow, cols)

    execs, esrc, esheet = [], "", ""
    beste = None
    if getattr(a, "exec_file", None):
        ef = hk.need_file(a.exec_file, ".xlsx", ".xlsm", ".csv", ".xls")
        esheets = read_sheets(ef, getattr(a, "exec_sheet", None))
        for name, rr in esheets:
            hrow2, cols2 = find_header(rr, E_ALIASES, E_ORDER)
            if hrow2 is None or "cid" not in cols2 or "result" not in cols2:
                continue
            score = len(cols2) + 3 * ("cid" in cols2) + 3 * ("result" in cols2) + 2 * ("round" in cols2)
            if beste is None or score > beste[0]:
                beste = (score, name, rr, hrow2, cols2)
        if beste is None:
            raise hk.UserError("执行记录里没认出「用例编号」「结果」：表头写 用例编号 / 执行结果")
        _, esheet, rr, hrow2, cols2 = beste
        execs = parse_execs(rr, hrow2, cols2)
        esrc = ef.name
    else:
        for name, rr in sheets:
            if name == sheet:
                continue
            hrow2, cols2 = find_header(rr, E_ALIASES, E_ORDER)
            if hrow2 is None or "cid" not in cols2 or "result" not in cols2:
                continue
            score = len(cols2) + 3 * ("cid" in cols2) + 3 * ("result" in cols2) + 2 * ("round" in cols2)
            if "round" not in cols2 and "by" not in cols2 and "bug" not in cols2:
                continue
            if beste is not None and execs and score <= beste[0]:
                continue
            beste = (score, name, rr, hrow2, cols2)
            execs = parse_execs(rr, hrow2, cols2)
            esrc, esheet = f.name, name

    if not cases:
        raise hk.UserError("表头认出来了，但一条用例也没读到：检查是不是从表头下面就开始空着")
    all_cases = cases
    dups, seen, cases = {}, set(), []
    for c in all_cases:
        if c["key"] and c["key"] in seen:
            dups[c["key"]] = dups.get(c["key"], 0) + 1
            continue
        if c["key"]:
            seen.add(c["key"])
        cases.append(c)
    for c in cases:
        if c["key"] in dups:
            c["dup_n"] = dups[c["key"]]

    byid = {}
    for c in cases:
        if c["key"] and c["key"] not in byid:
            byid[c["key"]] = c
    for e in execs:
        c = byid.get(e["key"])
        e["case"] = c
        if c is not None:
            c["execs"].append(e)
    for c in cases:
        c["execs"].sort(key=lambda x: (x["round"] if x["round"] is not None else -1, x["row"]))
        if c["execs"]:
            last = c["execs"][-1]
            c["latest"] = last
            c["status"] = last["result"] or "未执行"

    stats = compute(cases)
    probs = validate(all_cases, cases, execs, cols)
    return {"f": f, "sheet": sheet, "cases": cases, "rows_total": len(all_cases),
            "dups": dups, "execs": execs, "esrc": esrc, "esheet": esheet,
            "cols": cols, "stats": stats, "probs": probs}


# ---------- 算数 ----------

def rate(a, b):
    return a / b if b else None


def summarize(cases):
    d = {"total": len(cases), "executed": 0, "passed": 0, "failed": 0, "blocked": 0,
         "notrun": 0, "p0": 0, "p0_executed": 0, "p0_passed": 0, "bugset": set()}
    for c in cases:
        st = c["status"]
        if st == "通过":
            d["passed"] += 1
        elif st == "失败":
            d["failed"] += 1
        elif st == "阻塞":
            d["blocked"] += 1
        else:
            d["notrun"] += 1
        if c["pri"] == "P0":
            d["p0"] += 1
            if st in ("通过", "失败", "阻塞"):
                d["p0_executed"] += 1
            if st == "通过":
                d["p0_passed"] += 1
        for e in c["execs"]:
            d["bugset"].update(e["bugs"])
    d["executed"] = d["passed"] + d["failed"] + d["blocked"]
    d["exec_rate"] = rate(d["executed"], d["total"])
    d["pass_rate"] = rate(d["passed"], d["executed"])
    d["fail_rate"] = rate(d["failed"], d["executed"])
    d["block_rate"] = rate(d["blocked"], d["executed"])
    d["p0_exec_rate"] = rate(d["p0_executed"], d["p0"])
    d["p0_pass_rate"] = rate(d["p0_passed"], d["p0_executed"])
    d["bug_n"] = len(d["bugset"])
    d["bug_density"] = rate(d["bug_n"], d["total"])
    return d


def compute(cases):
    total = summarize(cases)
    modules = []
    names = []
    for c in cases:
        m = c["module"] or "（未填模块）"
        if m not in names:
            names.append(m)
    for m in names:
        d = summarize([c for c in cases if (c["module"] or "（未填模块）") == m])
        d["module"] = m
        modules.append(d)

    rounds = {}
    for c in cases:
        for e in c["execs"]:
            rk = e["round"]
            r = rounds.setdefault(rk, {"round": rk, "label": e["round_label"], "records": {}})
            # 同一轮同一用例多条，按行号取最后一条
            old = r["records"].get(c["key"])
            if old is None or e["row"] > old["row"]:
                r["records"][c["key"]] = e
    rlist = []
    for rk in sorted(rounds, key=lambda x: (x is None, x if x is not None else 0)):
        r = rounds[rk]
        recs = list(r["records"].values())
        passed = sum(1 for e in recs if e["result"] == "通过")
        failed = sum(1 for e in recs if e["result"] == "失败")
        blocked = sum(1 for e in recs if e["result"] == "阻塞")
        notrun = len(recs) - passed - failed - blocked
        exec_n = passed + failed + blocked
        rlist.append({"round": rk, "label": r["label"], "covered": len(recs),
                      "passed": passed, "failed": failed, "blocked": blocked, "notrun": notrun,
                      "exec_n": exec_n,
                      "cover_rate": rate(len(recs), len(cases)),
                      "pass_rate": rate(passed, exec_n),
                      "fail_rate": rate(failed, exec_n),
                      "delta": None})
    prev = None
    for r in rlist:
        if prev is not None and prev["pass_rate"] is not None and r["pass_rate"] is not None:
            r["delta"] = r["pass_rate"] - prev["pass_rate"]
        prev = r

    pri = []
    for p in P_ORDER:
        d = summarize([c for c in cases if c["pri"] == p])
        d["pri"] = p
        pri.append(d)
    unknown = [c for c in cases if c["pri"] is None]
    if unknown:
        d = summarize(unknown)
        d["pri"] = "（认不出）"
        pri.append(d)

    bugmap = {}
    for c in cases:
        for e in c["execs"]:
            for b in e["bugs"]:
                item = bugmap.setdefault(b, {"bug": b, "cases": [], "modules": set(),
                                             "pris": set(), "rounds": set(), "status": set()})
                if c["raw_id"] not in item["cases"]:
                    item["cases"].append(c["raw_id"])
                item["modules"].add(c["module"] or "（未填模块）")
                if c["pri"]:
                    item["pris"].add(c["pri"])
                item["rounds"].add(e["round_label"])
                item["status"].add(c["status"])
    bugs = sorted(bugmap.values(), key=lambda x: (x["bug"],))
    failed_nobug = [c for c in cases if c["status"] == "失败"
                    and not any(e["result"] == "失败" and e["bugs"] for e in c["execs"])]
    return {"total": total, "modules": modules, "rounds": rlist, "pri": pri,
            "bugs": bugs, "failed_nobug": failed_nobug}


# ---------- 问题 ----------

def validate(all_cases, cases, execs, cols):
    probs = []

    def add(lv, cat, row, cid, what, fix):
        probs.append({"lv": lv, "cat": cat, "row": row, "cid": cid, "what": what, "fix": fix})

    seen = {}
    for c in all_cases:
        if not c["raw_id"]:
            add("✘", "用例编号", c["row"], "", "没写用例编号", "补上编号，执行记录靠它和用例对上")
            continue
        seen.setdefault(c["key"], []).append(c)
    for cs in seen.values():
        if len(cs) > 1:
            rows = [c["row"] for c in cs]
            for c in cs[1:]:
                add("✘", "重复用例", c["row"], c["raw_id"],
                    f"用例编号「{c['raw_id']}」重复（第 {'、'.join(str(x) for x in rows)} 行）",
                    "同一个编号只能有一条用例：重复的删掉，或者把功能不同的改成新编号")

    for c in all_cases:
        if c["raw_pri"] and c["pri"] is None:
            add("✘", "优先级", c["row"], c["raw_id"] or "",
                f"优先级「{c['raw_pri']}」认不出", "只能写 P0 / P1 / P2 / P3（写 0–3 也认）")
        if not c["module"]:
            add("⚠", "模块", c["row"], c["raw_id"] or "", "没写模块",
                "补上模块：按模块的执行率、通过率、缺陷密度都靠它分")
        if not c["steps"]:
            add("⚠", "步骤", c["row"], c["raw_id"] or "", "没写步骤", "补上操作步骤，执行的人才知道怎么点")
        if not c["expect"]:
            add("⚠", "预期", c["row"], c["raw_id"] or "", "没写预期结果",
                "补上预期结果：没有预期就判断不了通过还是失败")
        if not c["pri"] and not c["raw_pri"]:
            add("⚠", "优先级", c["row"], c["raw_id"] or "", "没写优先级",
                "按 P0–P3 补上：P0 通过率是上线前必看的")

    known = {c["key"] for c in cases}
    for e in execs:
        if not e["raw_id"]:
            add("✘", "执行记录", e["row"], "", "执行记录没写用例编号",
                "补上用例编号，或者在用例表里补一条对应用例")
            continue
        if e["key"] not in known:
            add("✘", "用例不存在", e["row"], e["raw_id"],
                f"执行记录里的用例「{e['raw_id']}」在用例表里没有",
                "核对编号（大小写、横杠、前后空格）；用例表漏了就在用例表补上")
        if not e["raw_result"]:
            add("⚠", "结果", e["row"], e["raw_id"], "结果没填",
                "填 通过 / 失败 / 阻塞 / 未执行；没填的按未执行算，会拉低执行率")
        elif e["result"] is None:
            add("✘", "结果", e["row"], e["raw_id"],
                f"结果「{e['raw_result']}」认不出",
                "只能写 通过 / 失败 / 阻塞 / 未执行；重测、待定这类归不进去，先定成其中一种")
        if e["result"] == "失败" and not e["bugs"]:
            add("✘", "失败无缺陷", e["row"], e["raw_id"],
                f"{e['round_label']}结果失败，但没写缺陷号",
                "失败要么登记缺陷号（有多个用逗号隔开），要么改成通过/阻塞并写清原因")
        if e["round"] is None and str(e["round_label"]) == "未标轮次":
            add("⚠", "轮次", e["row"], e["raw_id"], "没写轮次", "补上轮次（1、2、第一轮 都认）")
        if not e["by"]:
            add("⚠", "执行人", e["row"], e["raw_id"], "没写执行人", "补上执行人，出问题好找人")
        if e["result"] in ("阻塞", "未执行") and not e["reason"]:
            add("⚠", "原因", e["row"], e["raw_id"],
                f"结果「{e['result']}」但没写原因", "在备注或原因列写清卡在哪：环境、数据、依赖、时间")

    probs.sort(key=lambda p: (0 if p["lv"] == "✘" else 1, p["row"] or 0))
    return probs


# ---------- Excel ----------

def head_row(ws, row, head, widths=None, freeze=None):
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    fill = PatternFill("solid", fgColor="DCE6F1")
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = Font(bold=True)
        c.fill = fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    if widths:
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w
    if freeze:
        ws.freeze_panes = freeze


def ledger_xlsx(out, data, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    grey = PatternFill("solid", fgColor="EDEDED")
    green = PatternFill("solid", fgColor="E2EFDA")
    wb = Workbook()
    cases = data["cases"]
    st = data["stats"]
    total = st["total"]

    # 一、用例
    ws = wb.active
    ws.title = "用例"
    ws["A1"] = "用例台账（一行一条用例，最新结果取最近一轮）"
    ws["A1"].font = Font(bold=True, size=13)
    for i, t in enumerate(meta, 2):
        ws.cell(i, 1, t)
    hrow = 2 + len(meta) + 1
    head = ["序号", "模块", "功能", "用例编号", "优先级", "前置条件", "步骤", "预期结果",
            "最新结果", "执行轮次", "执行人", "缺陷号", "执行次数", "备注"]
    head_row(ws, hrow, head, [5, 14, 18, 16, 7, 20, 40, 40, 9, 10, 9, 14, 8, 20],
             freeze=ws.cell(hrow + 1, 4))
    for i, c in enumerate(cases, 1):
        r = hrow + i
        last = c["latest"]
        vals = [i, c["module"], c["func"], c["raw_id"], c["pri"] or c["raw_pri"],
                c["pre"], c["steps"], c["expect"], c["status"],
                last["round_label"] if last else "",
                last["by"] if last else "",
                "；".join(last["bugs"]) if last and last["bugs"] else "",
                len(c["execs"]),
                (c["note"] + "；" if c["note"] else "")
                + (f"编号在表里出现 {c['dup_n'] + 1} 次，按一条算" if c.get("dup_n") else "")]
        for j, v in enumerate(vals, 1):
            cell = ws.cell(r, j, v)
            if j in (6, 7, 8, 14):
                cell.alignment = Alignment(wrap_text=True, vertical="top")
            elif j in (1, 5, 9, 10, 13):
                cell.alignment = Alignment(horizontal="center")
        ws.cell(r, 9).fill = PatternFill("solid", fgColor=STATUS_FILL[c["status"]])
        if c["pri"] == "P0":
            ws.cell(r, 5).font = Font(bold=True, color="C00000")

    # 二、执行统计
    ws2 = wb.create_sheet("执行统计")
    ws2["A1"] = "执行统计（按已执行算通过率：通过 ÷（通过 + 失败 + 阻塞））"
    ws2["A1"].font = Font(bold=True, size=13)
    lines = [
        f"用例 {total['total']} 条：已执行 {total['executed']}，未执行 {total['notrun']}，"
        f"执行率 {pct(total['exec_rate'])}",
        f"通过 {total['passed']}、失败 {total['failed']}、阻塞 {total['blocked']}；"
        f"通过率 {pct(total['pass_rate'])}，失败率 {pct(total['fail_rate'])}",
        f"P0 用例 {total['p0']} 条：已执行 {total['p0_executed']}，"
        f"P0 通过率 {pct(total['p0_pass_rate'])}",
        f"关联缺陷 {total['bug_n']} 个，缺陷密度 {total['bug_density']:.2f} 个/用例"
        if total["bug_density"] is not None else "关联缺陷 0 个",
    ]
    for i, t in enumerate(lines, 2):
        ws2.cell(i, 1, t)
    r0 = 2 + len(lines) + 2
    ws2.cell(r0 - 1, 1, "按轮次").font = Font(bold=True, size=12)
    head = ["轮次", "本轮用例", "覆盖（占总用例）", "通过", "失败", "阻塞", "未执行",
            "通过率", "失败率", "与上轮比"]
    head_row(ws2, r0, head, [12, 10, 14, 7, 7, 7, 8, 9, 9, 11], freeze=f"A{r0 + 1}")
    for i, r in enumerate(st["rounds"], 1):
        row = r0 + i
        vals = [r["label"], r["covered"], pct(r["cover_rate"]), r["passed"], r["failed"],
                r["blocked"], r["notrun"], pct(r["pass_rate"]), pct(r["fail_rate"]),
                f"{r['delta'] * 100:+.1f}pp" if r["delta"] is not None else "—"]
        for j, v in enumerate(vals, 1):
            c = ws2.cell(row, j, v)
            if j == 1:
                c.alignment = Alignment(horizontal="center")
        if r["delta"] is not None and r["delta"] < 0:
            ws2.cell(row, 10).fill = red
        elif r["delta"] is not None and r["delta"] > 0:
            ws2.cell(row, 10).fill = green
    if not st["rounds"]:
        ws2.cell(r0 + 1, 1, "没有执行记录")

    # 三、按模块
    ws3 = wb.create_sheet("按模块")
    head = ["模块", "用例数", "已执行", "未执行", "执行率", "通过", "失败", "阻塞",
            "通过率（按已执行）", "失败率", "P0 用例", "P0 通过率", "关联缺陷", "缺陷密度"]
    head_row(ws3, 1, head, [16, 8, 8, 8, 9, 7, 7, 7, 15, 9, 8, 11, 9, 10], freeze="B2")
    for i, m in enumerate(st["modules"], 2):
        vals = [m["module"], m["total"], m["executed"], m["notrun"], pct(m["exec_rate"]),
                m["passed"], m["failed"], m["blocked"], pct(m["pass_rate"]), pct(m["fail_rate"]),
                m["p0"], pct(m["p0_pass_rate"]), m["bug_n"],
                f"{m['bug_density']:.2f}" if m["bug_density"] is not None else "—"]
        for j, v in enumerate(vals, 1):
            ws3.cell(i, j, v)
        if m["pass_rate"] is not None and m["pass_rate"] < 1:
            ws3.cell(i, 9).fill = yellow
    r = 2 + len(st["modules"])
    vals = ["合计", total["total"], total["executed"], total["notrun"], pct(total["exec_rate"]),
            total["passed"], total["failed"], total["blocked"], pct(total["pass_rate"]),
            pct(total["fail_rate"]), total["p0"], pct(total["p0_pass_rate"]), total["bug_n"],
            f"{total['bug_density']:.2f}" if total["bug_density"] is not None else "—"]
    for j, v in enumerate(vals, 1):
        c = ws3.cell(r, j, v)
        c.font = Font(bold=True)
        c.fill = head_fill

    # 四、缺陷关联
    ws4 = wb.create_sheet("缺陷关联")
    head = ["缺陷号", "涉及用例数", "用例编号", "模块", "优先级", "涉及轮次", "用例最新结果"]
    head_row(ws4, 1, head, [14, 10, 34, 16, 10, 16, 14], freeze="B2")
    for i, b in enumerate(st["bugs"], 2):
        vals = [b["bug"], len(b["cases"]), "、".join(b["cases"]), "、".join(sorted(b["modules"])),
                "、".join(sorted(b["pris"], key=lambda x: P_ORDER.index(x))) or "—",
                "、".join(b["rounds"]), "、".join(sorted(b["status"], key=lambda x: STATUS_ORDER[x]))]
        for j, v in enumerate(vals, 1):
            c = ws4.cell(i, j, v)
            if j in (3, 4):
                c.alignment = Alignment(wrap_text=True, vertical="top")
    r = 2 + len(st["bugs"])
    ws4.cell(r + 1, 1, "失败但没登记缺陷的用例").font = Font(bold=True, size=12)
    head_row(ws4, r + 2, ["用例编号", "模块", "功能", "优先级", "执行轮次", "执行人", "备注"],
             [16, 14, 20, 8, 10, 9, 24])
    for i, c in enumerate(st["failed_nobug"], 1):
        last = c["latest"]
        vals = [c["raw_id"], c["module"], c["func"], c["pri"] or c["raw_pri"],
                last["round_label"] if last else "", last["by"] if last else "", c["note"]]
        for j, v in enumerate(vals, 1):
            ws4.cell(r + 2 + i, j, v)
    if not st["failed_nobug"]:
        ws4.cell(r + 3, 1, "没有：失败的用例都登记了缺陷号")

    # 五、未执行清单
    ws5 = wb.create_sheet("未执行清单")
    head = ["状态", "模块", "用例编号", "功能", "优先级", "轮次", "执行人", "原因", "怎么处理"]
    head_row(ws5, 1, head, [8, 14, 16, 20, 7, 10, 9, 34, 40], freeze="C2")
    todo = [c for c in cases if c["status"] in ("未执行", "阻塞")]
    for i, c in enumerate(todo, 2):
        last = c["latest"]
        if not last:
            reason, how = "没有执行记录", "排进下一轮；不测的写明原因并和需求方确认"
        elif c["status"] == "阻塞":
            reason = last["reason"] or "（没写原因）"
            how = "解除阻塞后重测：环境、数据、依赖问题找对应的人"
        else:
            reason = last["reason"] or ("结果写成「%s」认不出" % last["raw_result"] if last["raw_result"] else "（没写原因）")
            how = "补执行，或者和需求方确认这轮不测"
        vals = [c["status"], c["module"], c["raw_id"], c["func"], c["pri"] or c["raw_pri"],
                last["round_label"] if last else "", last["by"] if last else "", reason, how]
        for j, v in enumerate(vals, 1):
            cell = ws5.cell(i, j, v)
            if j in (8, 9):
                cell.alignment = Alignment(wrap_text=True, vertical="top")
        ws5.cell(i, 1).fill = yellow if c["status"] == "阻塞" else grey
    if not todo:
        ws5.cell(2, 1, "全部用例都执行了")
    wb.save(str(out))


# ---------- Markdown ----------

def md_table(head, rows):
    out = ["| " + " | ".join(head) + " |", "|" + "|".join("---" for _ in head) + "|"]
    for r in rows:
        out.append("| " + " | ".join("" if v is None else str(v).replace("|", "/") for v in r) + " |")
    return "\n".join(out)


def report_md(out, data, meta):
    st = data["stats"]
    total = st["total"]
    cases = data["cases"]
    todo = [c for c in cases if c["status"] in ("未执行", "阻塞")]
    L = ["# 测试用例与执行报告", ""]
    L += meta
    L.append("")
    L.append("## 一、总体")
    L.append("")
    L.append(f"- 用例 {total['total']} 条：已执行 {total['executed']}，未执行 {total['notrun']}，"
             f"执行率 {pct(total['exec_rate'])}")
    L.append(f"- 通过 {total['passed']}、失败 {total['failed']}、阻塞 {total['blocked']}；"
             f"通过率 {pct(total['pass_rate'])}（按已执行），失败率 {pct(total['fail_rate'])}")
    L.append(f"- P0 用例 {total['p0']} 条：已执行 {total['p0_executed']}，"
             f"P0 通过率 {pct(total['p0_pass_rate'])}")
    L.append(f"- 关联缺陷 {total['bug_n']} 个，缺陷密度 "
             f"{('%.2f 个/用例' % total['bug_density']) if total['bug_density'] is not None else '—'}")
    L.append(f"- 失败但没登记缺陷：{len(st['failed_nobug'])} 条")
    L.append("")
    L.append("## 二、按模块")
    L.append("")
    L.append(md_table(
        ["模块", "用例", "已执行", "未执行", "执行率", "通过", "失败", "阻塞", "通过率", "P0 通过率", "缺陷", "缺陷密度"],
        [[m["module"], m["total"], m["executed"], m["notrun"], pct(m["exec_rate"]), m["passed"],
          m["failed"], m["blocked"], pct(m["pass_rate"]), pct(m["p0_pass_rate"]), m["bug_n"],
          ("%.2f" % m["bug_density"]) if m["bug_density"] is not None else "—"] for m in st["modules"]]))
    L.append("")
    L.append("## 三、按轮次")
    L.append("")
    if st["rounds"]:
        L.append(md_table(
            ["轮次", "本轮用例", "覆盖", "通过", "失败", "阻塞", "未执行", "通过率", "与上轮比"],
            [[r["label"], r["covered"], pct(r["cover_rate"]), r["passed"], r["failed"],
              r["blocked"], r["notrun"], pct(r["pass_rate"]),
              ("%+.1fpp" % (r["delta"] * 100)) if r["delta"] is not None else "—"]
             for r in st["rounds"]]))
        if len(st["rounds"]) > 1:
            first, last = st["rounds"][0], st["rounds"][-1]
            if first["pass_rate"] is not None and last["pass_rate"] is not None:
                diff = (last["pass_rate"] - first["pass_rate"]) * 100
                L.append("")
                L.append(f"从{first['label']}到{last['label']}，通过率变化 {diff:+.1f} 个百分点"
                         + ("，修缺陷有效果。" if diff > 0 else "，没改善或在下滑，先看失败的用例是不是同一批。"))
    else:
        L.append("没有执行记录。")
    L.append("")
    L.append("## 四、按优先级")
    L.append("")
    L.append(md_table(
        ["优先级", "用例", "已执行", "通过", "失败", "阻塞", "通过率", "缺陷密度"],
        [[p["pri"], p["total"], p["executed"], p["passed"], p["failed"], p["blocked"],
          pct(p["pass_rate"]),
          ("%.2f" % p["bug_density"]) if p["bug_density"] is not None else "—"] for p in st["pri"]]))
    L.append("")
    L.append("## 五、缺陷关联")
    L.append("")
    if st["bugs"]:
        L.append(md_table(
            ["缺陷号", "涉及用例", "模块", "涉及轮次"],
            [[b["bug"], "、".join(b["cases"]), "、".join(sorted(b["modules"])),
              "、".join(b["rounds"])] for b in st["bugs"]]))
        L.append("")
        L.append("缺陷密度 = 关联缺陷数 ÷ 用例数，只看数量不看等级；严重度、修复时长要另算。")
    else:
        L.append("执行记录里没有登记缺陷号。")
    if st["failed_nobug"]:
        L.append("")
        L.append("失败但没登记缺陷：" + "、".join(c["raw_id"] for c in st["failed_nobug"]))
    L.append("")
    L.append("## 六、未执行和阻塞")
    L.append("")
    if todo:
        L.append(md_table(
            ["状态", "模块", "用例编号", "优先级", "原因"],
            [[c["status"], c["module"], c["raw_id"], c["pri"] or c["raw_pri"],
              (c["latest"]["reason"] if c["latest"] and c["latest"]["reason"] else
               ("没有执行记录" if not c["latest"] else "（没写原因）"))] for c in todo]))
    else:
        L.append("全部用例都执行了。")
    L.append("")
    L.append("## 七、建议")
    L.append("")
    acts = []
    if total["p0_pass_rate"] is not None and total["p0_pass_rate"] < 1:
        acts.append("P0 还没全过：上线前必须全部通过，先处理 P0 的失败和阻塞。")
    if st["failed_nobug"]:
        acts.append("失败的用例把缺陷号补上：" + "、".join(c["raw_id"] for c in st["failed_nobug"][:6])
                    + ("……" if len(st["failed_nobug"]) > 6 else "") + "。")
    blocked = [c for c in cases if c["status"] == "阻塞"]
    if blocked:
        acts.append(f"{len(blocked)} 条阻塞没解决：按原因找环境、数据或依赖的负责人，解除后补测。")
    if total["notrun"]:
        acts.append(f"{total['notrun']} 条没执行：排进下一轮；这轮确定不测的写明原因并让需求方确认。")
    if len(st["rounds"]) > 1 and any(r["delta"] is not None and r["delta"] < 0 for r in st["rounds"]):
        acts.append("通过率有下滑的轮次：看是不是新改了功能没补用例，或者回归范围漏了。")
    if not acts:
        acts.append("这轮没查出问题，按计划继续；下轮重点看新增功能的用例覆盖。")
    for i, x in enumerate(acts, 1):
        L.append(f"{i}. {x}")
    L.append("")
    L.append("## 八、口径和没算的")
    L.append("")
    L.append("- 执行率 = 已执行用例 ÷ 用例总数；「阻塞」算已执行，但不算通过。")
    L.append("- 通过率 = 通过 ÷（通过 + 失败 + 阻塞），也就是按已执行算；没执行的用例不进分母。")
    L.append("- 一条用例跨多轮时，最新结果取轮次最大的一条；同一轮有多条（重测）取表里靠后的那条。")
    L.append("- 缺陷密度 = 关联缺陷号去重后的个数 ÷ 用例数，不区分缺陷等级，也不看修复情况。")
    L.append("- 用例里的步骤和预期只做展示，脚本不判断写得对不对；执行结论以执行记录为准。")
    L.append("- 通过率、缺陷密度只说明这轮测了什么，不代表上线风险；还要看需求变更、缺陷等级和回归范围。")
    L.append("")
    L.append(f"> {DISCLAIM}")
    out.write_text("\n".join(L) + "\n", encoding="utf-8")


# ---------- 命令 ----------

def cmd_report(a):
    data = load(a)
    st = data["stats"]
    total = st["total"]
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(out_dir / "用例台账.xlsx")
    md = hk.new_path(out_dir / "测试报告.md")

    meta = [f"数据来源：{data['f'].name}（工作表「{data['sheet']}」）"
            + (f"；执行记录：{data['esrc']}（工作表「{data['esheet']}」）" if data["execs"] else "；没有执行记录")
            + f"，生成日期 {date.today().isoformat()}。"
            + (f"表里 {data['rows_total']} 行，按用例编号去重后 {len(data['cases'])} 条（重复的见 check）。"
               if data["rows_total"] != len(data["cases"]) else ""),
            "口径：执行率 = 已执行 ÷ 总数；通过率 = 通过 ÷（通过 + 失败 + 阻塞）；"
            "缺陷密度 = 去重缺陷号 ÷ 用例数。"]
    ledger_xlsx(xls, data, meta)
    report_md(md, data, meta)

    print(f"读表：{data['f'].name}（工作表「{data['sheet']}」）　{len(data['cases'])} 条用例"
          f"　执行记录：{(data['esrc'] + '（工作表「' + data['esheet'] + '」）') if data['execs'] else '没有'}"
          f" 共 {len(data['execs'])} 条")
    if data["rows_total"] != len(data["cases"]):
        print(f"  表里 {data['rows_total']} 行，按用例编号去重后 {len(data['cases'])} 条："
              + "、".join(k for k in data["dups"]))
    print("认出 " + str(len(data["cols"])) + " 列："
          + "、".join(ROLE_NAME[r] for r in C_ORDER if r in data["cols"]))
    if not data["execs"]:
        print("  ⚠ 没读到执行记录：执行率、通过率、缺陷密度都算不了，只能出用例清单")

    print(f"\n一、总体（用例 {total['total']}，已执行 {total['executed']}，"
          f"执行率 {pct(total['exec_rate'])}，通过率 {pct(total['pass_rate'])}）")
    print(f"  通过 {total['passed']}、失败 {total['failed']}、阻塞 {total['blocked']}、"
          f"未执行 {total['notrun']}")
    print(f"  P0 用例 {total['p0']} 条，P0 通过率 {pct(total['p0_pass_rate'])}；"
          f"关联缺陷 {total['bug_n']} 个，缺陷密度 "
          + (f"{total['bug_density']:.2f}" if total["bug_density"] is not None else "—") + " 个/用例")

    print("\n二、按模块")
    rows = [[m["module"], m["total"], m["executed"], pct(m["exec_rate"]), m["passed"], m["failed"],
             m["blocked"], pct(m["pass_rate"]), m["p0"], pct(m["p0_pass_rate"]), m["bug_n"]]
            for m in st["modules"]]
    if rows:
        print_table(["模块", "用例", "已执行", "执行率", "通过", "失败", "阻塞", "通过率", "P0", "P0通过", "缺陷"], rows)

    print("\n三、按轮次")
    if st["rounds"]:
        print_table(["轮次", "用例", "覆盖", "通过", "失败", "阻塞", "未执行", "通过率", "与上轮比"],
                    [[r["label"], r["covered"], pct(r["cover_rate"]), r["passed"], r["failed"],
                      r["blocked"], r["notrun"], pct(r["pass_rate"]),
                      f"{r['delta'] * 100:+.1f}pp" if r["delta"] is not None else "—"]
                     for r in st["rounds"]])
    else:
        print("  没有执行记录。")

    todo = [c for c in data["cases"] if c["status"] in ("未执行", "阻塞")]
    print(f"\n四、未执行 / 阻塞（{len(todo)} 条）")
    if todo:
        for c in todo[:10]:
            why = (c["latest"]["reason"] if c["latest"] and c["latest"]["reason"] else "没写原因")
            print(f"  【{c['status']}】{c['raw_id']} {c['module']}　{why}")
        if len(todo) > 10:
            print(f"  …… 还有 {len(todo) - 10} 条，见台账「未执行清单」页")
    else:
        print("  全部用例都执行了。")

    bad = [p for p in data["probs"] if p["lv"] == "✘"]
    warn = [p for p in data["probs"] if p["lv"] == "⚠"]
    print(f"\n数据检查：✘ {len(bad)} 条，⚠ {len(warn)} 条"
          + ("（先跑 check 看怎么改）" if bad or warn else ""))

    print("\n已生成：")
    print(f"  {xls}")
    print("    5 张表：用例（含最新结果）、执行统计（总体 + 按轮次）、按模块、缺陷关联、未执行清单")
    print(f"  {md}")
    print("    八个部分：总体、按模块、按轮次、按优先级、缺陷关联、未执行和阻塞、建议、口径")
    return 0


def cmd_check(a):
    data = load(a)
    probs = data["probs"]
    bad = [p for p in probs if p["lv"] == "✘"]
    warn = [p for p in probs if p["lv"] == "⚠"]
    print(f"用例数据检查：{data['f'].name}（工作表「{data['sheet']}」）"
          f"　{len(data['cases'])} 条用例、{len(data['execs'])} 条执行记录")
    print("认出 " + str(len(data["cols"])) + " 列："
          + "、".join(ROLE_NAME[r] for r in C_ORDER if r in data["cols"]))
    for role in ("cid", "module", "pri"):
        if role not in data["cols"]:
            print(f"  ⚠ 缺列：{ROLE_NAME[role]}")
    if not data["execs"]:
        print("  ⚠ 没读到执行记录：执行率和通过率算不了")
    print()

    def dump(items, tag, head):
        if not items:
            print(f"{tag} {head}（0）")
            return
        print(f"{tag} {head}（{len(items)}）")
        for i, p in enumerate(items, 1):
            print(f"  {i}. {p['cid'] or '（没写用例编号）'}（第 {p['row']} 行）　{p['what']}")
            print(f"     怎么改：{p['fix']}")

    dump(bad, "✘", "必须改：不改的话执行率、通过率、缺陷密度都会算歪")
    print()
    dump(warn, "⚠", "留意：数据缺口，不影响能不能跑，但影响报告可读性")
    print(f"\n合计：用例 {len(data['cases'])} 条、执行 {len(data['execs'])} 条，"
          f"✘ {len(bad)} 条，⚠ {len(warn)} 条")
    if bad:
        print("先把 ✘ 改掉，再跑 report；不然台账和测试报告里的数都不可信。")
    else:
        print("✘ 没有；可以跑 report 出台账和测试报告。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    chead = ["模块", "功能", "用例编号", "前置条件", "步骤", "预期结果", "优先级", "备注"]
    crows = [
        ["登录模块", "正常登录", "TC-LOGIN-001", "已注册账号，密码正确",
         "1. 打开登录页 2. 输入账号密码 3. 点登录", "进入首页，右上角显示用户名", "P0", ""],
        ["登录模块", "密码错误", "TC-LOGIN-002", "已注册账号",
         "1. 输入正确账号、错误密码 2. 点登录", "提示「账号或密码错误」，停留登录页", "P1", ""],
        ["登录模块", "账号锁定", "TC-LOGIN-003", "账号已连续输错 5 次",
         "1. 再输错一次密码", "账号锁定 30 分钟，提示联系管理员", "P1", ""],
        ["登录模块", "验证码过期", "TC-LOGIN-004", "打开登录页超过 5 分钟",
         "1. 输入过期验证码 2. 点登录", "提示验证码过期，可重新获取", "P2", ""],
        ["订单模块", "创建订单", "TC-ORDER-001", "有可用库存，客户已登录",
         "1. 选商品 2. 填数量 3. 提交订单", "生成订单，状态「待支付」，库存扣减", "P0", ""],
        ["订单模块", "修改订单", "TC-ORDER-002", "有「待支付」订单",
         "1. 打开订单 2. 改数量 3. 保存", "数量和金额同步更新", "P1", ""],
        ["订单模块", "取消订单", "TC-ORDER-003", "有「待支付」订单",
         "1. 点取消 2. 确认", "订单状态改为「已取消」，库存回滚", "P1", ""],
        ["订单模块", "取消订单（重复编号）", "TC-ORDER-003", "有「待支付」订单",
         "1. 取消后再次点取消", "按钮置灰，不能重复取消", "P1", "和上一行编号重复，示例问题"],
        ["订单模块", "订单导出", "TC-ORDER-004", "有 100 条以上订单",
         "1. 筛选日期 2. 点导出", "导出 Excel，条数和筛选结果一致", "P2", ""],
        ["订单模块", "订单金额校验", "TC-ORDER-005", "有折扣商品",
         "1. 加入折扣商品 2. 提交", "优惠金额计算正确，四舍五入到分", "P5", "优先级写错，示例问题"],
        ["报表模块", "日报表查询", "TC-REPORT-001", "有当天订单数据",
         "1. 选日期 2. 查询", "展示当天订单数、金额，和明细合计一致", "P1", ""],
        ["报表模块", "月报表导出", "TC-REPORT-002", "有整月数据",
         "1. 选月份 2. 导出", "导出 Excel，金额和系统合计一致", "P2", ""],
        ["报表模块", "报表权限", "TC-REPORT-003", "用无报表权限的账号登录",
         "1. 访问报表页", "提示无权限，不能看到数据", "P3", ""],
    ]
    ehead = ["轮次", "用例编号", "结果", "执行人", "缺陷号", "备注"]
    erows = [
        ["第一轮", "TC-LOGIN-001", "通过", "王敏", "", ""],
        ["第一轮", "TC-LOGIN-002", "通过", "王敏", "", ""],
        ["第一轮", "TC-LOGIN-003", "失败", "王敏", "BUG-101", "锁定时间只有 5 分钟"],
        ["第一轮", "TC-LOGIN-004", "阻塞", "李强", "", "测试环境短信网关不可用"],
        ["第一轮", "TC-ORDER-001", "通过", "李强", "", ""],
        ["第一轮", "TC-ORDER-002", "通过", "李强", "", ""],
        ["第一轮", "TC-ORDER-003", "通过", "陈曦", "", ""],
        ["第一轮", "TC-ORDER-004", "失败", "陈曦", "BUG-102", "导出条数少 1 条"],
        ["第一轮", "TC-REPORT-001", "通过", "王敏", "", ""],
        ["第一轮", "TC-REPORT-002", "通过", "陈曦", "", ""],
        ["第一轮", "TC-LOGIN-009", "通过", "王敏", "", "用例表里没有这个编号，示例问题"],
        ["第二轮", "TC-LOGIN-001", "通过", "王敏", "", ""],
        ["第二轮", "TC-LOGIN-002", "通过", "王敏", "", ""],
        ["第二轮", "TC-LOGIN-003", "通过", "王敏", "", "BUG-101 已修复"],
        ["第二轮", "TC-LOGIN-004", "通过", "李强", "", ""],
        ["第二轮", "TC-ORDER-001", "通过", "李强", "", ""],
        ["第二轮", "TC-ORDER-002", "通过", "李强", "", ""],
        ["第二轮", "TC-ORDER-003", "通过", "陈曦", "", ""],
        ["第二轮", "TC-ORDER-004", "失败", "陈曦", "", "还是少 1 条，没登记缺陷，示例问题"],
        ["第二轮", "TC-ORDER-005", "通过", "陈曦", "", ""],
        ["第二轮", "TC-REPORT-001", "通过", "王敏", "", ""],
        ["第二轮", "TC-REPORT-002", "重测", "陈曦", "", "结果写成「重测」，认不出，示例问题"],
        ["第二轮", "TC-REPORT-003", "未执行", "陈曦", "", "时间不够，下一轮补"],
    ]

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "测试用例.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "测试用例.xlsx"
    out = hk.new_path(out)

    wb = Workbook()
    ws = wb.active
    ws.title = "用例"
    ws["A1"] = "示例用例表（功能、编号、数据都是编的，只用来试 check / report）"
    ws["A1"].font = Font(bold=True, size=12)
    head_fill = PatternFill("solid", fgColor="DCE6F1")
    for j, h in enumerate(chead, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(crows, 3):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            if j in (4, 5, 6):
                c.alignment = Alignment(wrap_text=True, vertical="top")
    for j, w in enumerate([12, 20, 15, 26, 36, 34, 8, 26], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C3"

    ws2 = wb.create_sheet("执行记录")
    ws2["A1"] = "示例执行记录（一行一条：某轮某条用例的结果）"
    ws2["A1"].font = Font(bold=True, size=12)
    for j, h in enumerate(ehead, 1):
        c = ws2.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(erows, 3):
        for j, v in enumerate(row, 1):
            ws2.cell(i, j, v)
    for j, w in enumerate([9, 15, 9, 9, 12, 40], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    wb.save(str(out))

    print(f"已存：{out}")
    print(f"用例 {len(crows)} 条（3 个模块）、执行记录 {len(erows)} 条（两轮），故意留了 5 处问题：")
    print("  1. TC-ORDER-003 编号重复：两行是一个编号")
    print("  2. TC-ORDER-005 优先级写成 P5，认不出")
    print("  3. 执行记录里有 TC-LOGIN-009，用例表里没有")
    print("  4. 第二轮 TC-ORDER-004 失败但没登记缺陷号")
    print("  5. 第二轮 TC-REPORT-002 结果写成「重测」，认不出")
    print("\n另外：TC-LOGIN-004 第一轮阻塞（短信网关）、TC-REPORT-003 第二轮未执行，"
          "用来试未执行清单；第一轮 1 条失败在第二轮已修复，用来看按轮次的通过率变化。")
    print("\n接着跑：check 测试用例.xlsx　和　report 测试用例.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读用例表和执行记录、能写用例台账 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    print("测试报告 .md 是手写的，只用标准库，不需要额外装包。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="tc2.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    def common(c):
        c.add_argument("file")
        c.add_argument("--exec", dest="exec_file", help="执行记录单独放一个文件时指定")
        c.add_argument("--sheet", help="用例表在 Excel 的哪张表")
        c.add_argument("--exec-sheet", help="执行记录在 Excel 的哪张表")

    c = s.add_parser("report", help="出用例台账 Excel 和测试报告 Markdown")
    common(c)
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="查用例和执行的编号、优先级、结果、失败无缺陷")
    common(c)

    c = s.add_parser("sample", help="造一份示例用例表（3 个模块 13 条用例、两轮执行）")
    c.add_argument("--out", help="存成哪个文件或哪个目录")

    return hk.run(p, {"report": cmd_report, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
