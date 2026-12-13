"""账号权限矩阵：读岗位权限要求表（岗位、系统、应有权项）、人员岗位表（姓名、工号、部门、岗位、
在职状态、离职日期）和账号权限清单（工号或姓名、系统、账号、实际权限项、最后登录日期），
生成岗位×系统权限矩阵，比对实际权限查越权（有权限但岗位不需要）、缺权（岗位需要但没有）、
离职未回收、长期未登录（默认 90 天，可配）；按系统和部门汇总，出《权限矩阵.xlsx》
（岗位×权限、人员×权限、人员汇总、问题清单、按系统按部门）、《权限回收工单.xlsx》和《问题清单.md》。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import difflib
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from pathlib import Path

import hk_route as hk

DISCLAIM = ("矩阵只按三张表里的记录比对：越权 = 有权限但岗位要求表里没有，缺权 = 岗位要求有但账号里没有，"
            "离职未回收 = 离职日期已过或状态是离职、账号还在。权限项按文字比对（去掉空格、全半角、大小写差别），"
            "不做近义词归并；实际权限以系统后台的授权记录为准。")

DFL_DAYS = 90          # 长期未登录多少天算异常
ACTIVE = ("在职", "试用", "试用期", "在岗", "正式", "正式员工", "实习", "返聘")
GONE = ("离职", "已离职", "退休", "辞退", "解聘", "停薪留职", "已退休", "离岗", "解除")

HEAD_FILL = "DCE6F1"
RED_FILL = "FFC7CE"
YEL_FILL = "FFEB9C"
GRN_FILL = "C6EFCE"
GREY_FILL = "EDEDED"

ROLE_ALIASES = {
    "job": ("岗位", "职位", "职务", "岗位名称", "职位名称", "角色"),
    "system": ("系统", "系统名称", "应用系统", "业务系统", "所属系统", "系统名"),
    "perm": ("应有权项", "应有权限项", "应有权限", "权限要求", "应授权限", "应有权项清单", "权限项",
             "权限"),
}
PEOPLE_ALIASES = {
    "no": ("工号", "员工编号", "员工号", "人员编号", "职工号", "人员代码"),
    "name": ("姓名", "员工姓名", "人员姓名", "名字", "员工"),
    "dept": ("部门", "所属部门", "部门名称", "所在部门", "一级部门"),
    "job": ("岗位", "职位", "职务", "岗位名称", "职位名称"),
    "status": ("在职状态", "状态", "人员状态", "员工状态", "用工状态"),
    "leave": ("离职日期", "离职时间", "离职日", "离开日期", "最后工作日", "离职生效日"),
}
ACC_ALIASES = {
    "no": ("工号", "员工编号", "员工号", "人员编号", "职工号", "工号/姓名"),
    "name": ("姓名", "员工姓名", "账号姓名", "使用人", "持有人", "名字"),
    "system": ("系统", "系统名称", "应用系统", "业务系统", "所属系统"),
    "account": ("账号", "登录账号", "用户名", "账户", "账号名", "登录名", "帐号"),
    "perm": ("实际权限项", "实际权限", "现有权限", "已授权限", "权限项", "权限", "权限清单"),
    "last": ("最后登录日期", "最后登录", "最近登录", "最后登录时间", "登录日期", "最近登录日期"),
}
ROLE_ORDER = ["job", "system", "perm"]
PEOPLE_ORDER = ["no", "name", "dept", "job", "status", "leave"]
ACC_ORDER = ["no", "name", "system", "account", "perm", "last"]

ROLE_NAME = {"job": "岗位", "system": "系统", "perm": "权限项", "no": "工号", "name": "姓名",
             "dept": "部门", "status": "在职状态", "leave": "离职日期", "account": "账号",
             "last": "最后登录日期"}

KIND_ORDER = ["离职未回收", "越权", "缺权", "长期未登录"]
PRI = {"离职未回收": "高", "越权": "中", "缺权": "中", "长期未登录": "低"}
PRI_ORDER = {"高": 0, "中": 1, "低": 2}


# ---------- 表头 ----------

def norm(h):
    s = str(h if h is not None else "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def detect_columns(headers, alias, order):
    hs = [norm(h) for h in headers]
    found, used = {}, set()
    for role in order:
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            if h in alias[role]:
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
            hit = [a for a in alias[role] if a in h]
            if hit:
                cand.append((-max(len(a) for a in hit), ri, i, role))
    for _, _, i, role in sorted(cand):
        if role in found or i in used:
            continue
        found[role] = i
        used.add(i)
    return found


def find_header(rows, alias, order, need=()):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, alias, order)
        s = len(cols) * 2 + sum(3 for k in need if k in cols)
        if s > best[0]:
            best = (s, i, cols)
    return best[1], best[2]


def read_book(f, sheet, alias, order, need):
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
                raise hk.UserError(f"「{f.name}」里没有叫「{sheet}」的表；有：{'、'.join(wb.sheetnames)}")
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
            _, cols = find_header(rows, alias, order, need)
            s = len(cols) * 2 + sum(3 for k in need if k in cols)
            if best is None or s > best[0]:
                best = (s, name, rows)
        if best is None:
            raise hk.UserError(f"「{f.name}」是空的")
        return best[2], best[1]
    finally:
        wb.close()


# ---------- 日期和权限项 ----------

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)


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
            return date(1899, 12, 30) + timedelta(days=x)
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


def split_perms(v):
    if v is None or isinstance(v, bool):
        return []
    t = unicodedata.normalize("NFKC", str(v)).strip()
    if not t:
        return []
    return [p for p in (x.strip() for x in re.split(r"[、,，;；/／|｜\s]+", t)) if p]


def canon(p):
    return re.sub(r"\s+", "", unicodedata.normalize("NFKC", str(p))).lower()


def status_kind(st, leave, asof):
    s = str(st if st is not None else "").strip()
    if leave is not None and leave <= asof:
        return "gone"
    if s in GONE:
        return "gone"
    if s in ACTIVE or not s:
        return "active"
    return "unknown"


# ---------- 解析 ----------

def parse_roles(rows, hrow, cols):
    recs = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []
        if not any(str(v if v is not None else "").strip() for v in row):
            continue

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        job = str(g("job") or "").strip()
        system = str(g("system") or "").strip()
        raw = g("perm")
        if job in ("合计", "小计", "总计") or system in ("合计", "小计", "总计"):
            continue
        recs.append({"row": i + 1, "job": job, "system": system, "raw": raw,
                     "items": split_perms(raw)})
    return recs


def parse_people(rows, hrow, cols):
    recs = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []
        if not any(str(v if v is not None else "").strip() for v in row):
            continue

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        name = str(g("name") or "").strip()
        if name in ("合计", "小计", "总计"):
            continue
        rec = {"row": i + 1, "no": str(g("no") or "").strip(), "name": name,
               "dept": str(g("dept") or "").strip(), "job": str(g("job") or "").strip(),
               "status": str(g("status") or "").strip(), "leave_raw": g("leave"),
               "leave": parse_date(g("leave")), "bad": []}
        lv = str(g("leave") if g("leave") is not None else "").strip()
        if lv and rec["leave"] is None:
            rec["bad"].append(("leave", "date", lv))
        recs.append(rec)
    return recs


def parse_accounts(rows, hrow, cols, people):
    pmap = {p["no"]: p for p in people if p["no"]}
    nmap = {}
    for p in people:
        nmap.setdefault(p["name"], []).append(p)
    recs = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []
        if not any(str(v if v is not None else "").strip() for v in row):
            continue

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        no = str(g("no") or "").strip()
        name = str(g("name") or "").strip()
        if name in ("合计", "小计", "总计") or no in ("合计", "小计", "总计"):
            continue
        rec = {"row": i + 1, "no": no, "name": name,
               "system": str(g("system") or "").strip(),
               "account": str(g("account") or "").strip(),
               "raw": g("perm"), "items": split_perms(g("perm")),
               "last_raw": g("last"), "last": parse_date(g("last")), "bad": [],
               "person": None}
        lv = str(g("last") if g("last") is not None else "").strip()
        if lv and rec["last"] is None:
            rec["bad"].append(("last", "date", lv))
        if no and no in pmap:
            rec["person"] = pmap[no]
        elif no and name and len(nmap.get(name, [])) == 1:
            rec["person"] = nmap[name][0]
            rec["bad"].append(("no", "nomatch", no))
        elif no:
            rec["bad"].append(("no", "nomatch", no))
        elif name and len(nmap.get(name, [])) == 1:
            rec["person"] = nmap[name][0]
        elif name and len(nmap.get(name, [])) > 1:
            rec["bad"].append(("name", "dup", name))
        recs.append(rec)
    return recs


def build_roles(roles):
    out = {}
    order_sys, order_items = [], {}
    for r in roles:
        job, sysname = r["job"], r["system"]
        if not job or not sysname:
            continue
        js = out.setdefault(job, {})
        s = js.setdefault(sysname, {"items": [], "canon": set()})
        if sysname not in order_sys:
            order_sys.append(sysname)
            order_items[sysname] = []
        for it in r["items"]:
            c = canon(it)
            if c not in s["canon"]:
                s["canon"].add(c)
                s["items"].append(it)
                if c not in order_items[sysname]:
                    order_items[sysname].append(c)
    return out, order_sys, order_items


# ---------- 分析 ----------

def analyse(roles, people, accounts, asof, days):
    issues = []
    actual = {}      # (工号, 系统) -> set(canon)
    actual_lit = {}  # (工号, 系统) -> {canon: 字面写法}
    for a in accounts:
        p = a["person"]
        if p is None:
            continue
        key = (p["no"] or p["name"], a["system"])
        actual.setdefault(key, set())
        actual_lit.setdefault(key, {})
        for it in a["items"]:
            c = canon(it)
            actual[key].add(c)
            actual_lit[key].setdefault(c, it)

    def person_key(p):
        return p["no"] or p["name"]

    for p in people:
        pk = person_key(p)
        kind = status_kind(p["status"], p["leave"], asof)
        p["kind"] = kind
        if kind == "gone":
            continue
        for sysname, req in (roles.get(p["job"]) or {}).items():
            have = actual.get((pk, sysname), set())
            miss = [lit for c, lit in ((c, req["canon_lit"][c]) for c in req["canon"])
                    if c not in have]
            if not miss:
                continue
            accts = [a["account"] for a in accounts if a["person"] is p and a["system"] == sysname]
            issues.append({
                "kind": "缺权", "system": sysname, "no": p["no"], "name": p["name"],
                "dept": p["dept"], "job": p["job"],
                "account": "、".join(accts) if accts else "（没有这个系统的账号）",
                "items": miss,
                "detail": ("没有这个系统的账号，岗位要求的权限一项都没有"
                           if not accts else
                           f"账号有 {len(have)} 项，岗位要求 {len(req['canon'])} 项，缺 "
                           f"{len(miss)} 项"),
                "action": "补授：" + "、".join(miss),
                "priority": PRI["缺权"],
            })

    for a in accounts:
        p = a["person"]
        if p is None:
            continue
        pk = person_key(p)
        kind = p.get("kind") or status_kind(p["status"], p["leave"], asof)
        job_known = p["job"] in roles
        req = (roles.get(p["job"]) or {}).get(a["system"])
        if not job_known:
            over = []           # 岗位没有要求表：判断不了越权，check 会提示补表
            base = ""
        elif req is None:
            over = list(a["items"])
            base = "岗位要求表里没有这个系统的权限要求"
        else:
            over = [it for it in a["items"] if canon(it) not in req["canon"]]
            base = f"岗位「{p['job']}」在「{a['system']}」不需要这些权限"
        if kind == "gone":
            issues.append({
                "kind": "离职未回收", "system": a["system"], "no": p["no"], "name": p["name"],
                "dept": p["dept"], "job": p["job"], "account": a["account"], "items": a["items"],
                "detail": (f"离职日期 {p['leave'].isoformat()}，账号还在"
                           if p["leave"] else f"状态是「{p['status']}」，账号还在")
                          + (f"，还有 {len(a['items'])} 项权限" if a["items"] else ""),
                "action": "停用账号、回收全部权限；邮件和共享文件按离职交接流程转移",
                "priority": PRI["离职未回收"],
            })
            continue
        if over:
            issues.append({
                "kind": "越权", "system": a["system"], "no": p["no"], "name": p["name"],
                "dept": p["dept"], "job": p["job"], "account": a["account"], "items": over,
                "detail": f"{base}：多出 {len(over)} 项",
                "action": "移除：" + "、".join(over),
                "priority": PRI["越权"],
            })
        if a["last"] is not None and (asof - a["last"]).days > days:
            issues.append({
                "kind": "长期未登录", "system": a["system"], "no": p["no"], "name": p["name"],
                "dept": p["dept"], "job": p["job"], "account": a["account"], "items": a["items"],
                "detail": f"最后登录 {a['last'].isoformat()}，已经 {(asof - a['last']).days} 天没登录"
                          f"（阈值 {days} 天）",
                "action": "确认是否本人还在用：不用的停用账号；确需保留的写说明并降权",
                "priority": PRI["长期未登录"],
            })

    issues.sort(key=lambda x: (PRI_ORDER.get(x["priority"], 9),
                               KIND_ORDER.index(x["kind"]) if x["kind"] in KIND_ORDER else 9,
                               x["system"], x["name"]))
    return issues, actual, actual_lit


def role_with_literals(roles):
    """把 canon 映射回字面写法，缺权的提示才好读"""
    for job, sysmap in roles.items():
        for sysname, s in sysmap.items():
            s["canon_lit"] = {canon(it): it for it in s["items"]}
    return roles


# ---------- 检查 ----------

def validate(roles, people, accounts, cols_r, cols_p, cols_a, rf, pf, af):
    prob = []

    def add(lv, where, what, fix):
        prob.append((lv, where, what, fix))

    for r in roles:
        where = f"{rf.name} 第 {r['row']} 行"
        if not r["job"]:
            add("✘", where, "岗位空着", "补上岗位：矩阵和比对都按岗位来，岗位空了这一行用不上")
        if not r["system"]:
            add("✘", where, "系统空着", "补上系统名；同一个岗位在不同系统要分行写")
        if not r["items"]:
            add("⚠", where, f"「{r['job']}／{r['system']}」没写应有权项",
                "写上岗位在这个系统应有的权限项，多个用顿号分隔；确实不需要权限的，"
                "把这一行删掉，不要留着空行")

    seen = {}
    for p in people:
        for rn in ([p["row"]] if p["no"] else []):
            seen.setdefault(p["no"], []).append(p)
    for p in people:
        where = f"{pf.name} 第 {p['row']} 行"
        if not p["name"]:
            add("✘", where, "姓名空着", "补上姓名；账号清单按姓名找人的时候会用到")
        if not p["no"]:
            add("⚠", where, f"{p['name'] or '（没写姓名）'} 工号空着",
                "补上工号：账号清单优先按工号匹配，工号空着只能按姓名匹配，重名会认错")
        elif len(seen.get(p["no"], [])) > 1 and p["row"] == seen[p["no"]][0]["row"]:
            rows_ = "、".join(str(x["row"]) for x in seen[p["no"]])
            add("✘", where, f"工号「{p['no']}」重复（第 {rows_} 行）",
                "一人一个工号：把重复的改成新工号，或者合并成一行")
        if not p["job"]:
            add("✘", where, f"{p['name'] or '（没写姓名）'} 岗位空着",
                "补上岗位：不知道岗位就比不出越权和缺权")
        for role, kind, raw in p["bad"]:
            if role == "leave":
                add("✘", where, f"离职日期认不出：{raw}",
                    "改成 2026-09-30 这样（或 Excel 日期格式、2026年9月30日、20260930）；"
                    "在职的留空，别写「无」「—」")
        if p["status"] and status_kind(p["status"], None, date.min) not in ("active", "gone"):
            add("⚠", where, f"状态写的是「{p['status']}」，认不出",
                "状态写：在职、试用期、实习、离职、已离职、退休、辞退；在职的也可以留空")

    jobs_with_req = {r["job"] for r in roles if r["job"]}
    for job in dict.fromkeys(p["job"] for p in people if p["job"]):
        if job not in jobs_with_req:
            add("✘", pf.name, f"岗位「{job}」没有要求表",
                f"在 {rf.name} 里补上「{job}」在每个系统的应有权项；没有要求表就判断不了越权和缺权，"
                "这个岗位的人会被整段跳过")

    pmap = {p["no"]: p for p in people if p["no"]}
    nmap = {}
    for p in people:
        nmap.setdefault(p["name"], []).append(p)
    for a in accounts:
        where = f"{af.name} 第 {a['row']} 行"
        if not a["system"]:
            add("✘", where, "系统空着", "补上系统名：一行写一个系统的账号")
        if not a["account"]:
            add("⚠", where, f"{a['name'] or '（没写姓名）'} 账号空着",
                "补上登录账号；没有账号的空行直接删掉")
        if not a["no"] and not a["name"]:
            add("✘", where, "工号和姓名都空着", "至少写一个：优先写工号，工号是唯一能对上的")
        elif a["person"] is None:
            add("⚠", where, f"账号「{a['account'] or a['name']}」在人员岗位表里对不上"
                f"（{a['no'] or a['name']}）",
                "核对工号和姓名：人员表里补上这个人，或者改账号清单里的工号；"
                "重名的最好用工号，别只写姓名")
        for role, kind, raw in a["bad"]:
            if role == "last":
                add("✘", where, f"最后登录日期认不出：{raw}",
                    "改成 2026-11-30 这样；从来没有登录过的留空，别写「无」「从未」")
            elif role == "name":
                add("⚠", where, f"姓名「{raw}」在人员表里有重名，按姓名认不出是谁",
                    "在账号清单里补上工号，按工号匹配")
            elif role == "no":
                add("⚠", where, f"工号「{raw}」在人员岗位表里没有，只能按姓名的唯一匹配对上",
                    "核对工号：人员表里补上这个人，或者改账号清单里的工号；"
                    "对不上人的账号没法判断越权和缺权")
        if not a["items"]:
            add("⚠", where, f"账号「{a['account'] or '—'}」没写实际权限项",
                "补上这个账号现有的权限项；确实没有权限的，把这一行删掉或写「无」并在系统里确认")
        if not str(a["last_raw"] if a["last_raw"] is not None else "").strip():
            add("⚠", where, f"账号「{a['account'] or '—'}」没填最后登录日期",
                "补上最后登录日期，才能判断是不是长期没登录；没有登录记录的说明一下")

    # 权限项写法：归一后相同、字面不同
    lit = {}

    def collect(items, src):
        for it in items:
            lit.setdefault(canon(it), {}).setdefault(it, set()).add(src)

    for r in roles:
        collect(r["items"], rf.name)
    for a in accounts:
        collect(a["items"], af.name)
    for c, forms in sorted(lit.items()):
        if len(forms) > 1:
            names = "、".join(f"「{k}」" for k in list(forms)[:4])
            add("⚠", "权限项", f"权限项写法不一致：{names}（去掉空格和全半角差别后是同一项）",
                "统一成一种写法（建议照系统里的权限名称），不然比对会漏；改完再跑一遍")

    # 要求表和账号表里长得很像但写法不同的，多半是同一项权限写歪了
    req_items = [it for r in roles for it in r["items"]]
    acc_items = [it for a in accounts for it in a["items"]]
    seen_pair = set()
    for a in dict.fromkeys(req_items):
        for b in dict.fromkeys(acc_items):
            ca, cb = canon(a), canon(b)
            if ca == cb or min(len(ca), len(cb)) < 3:
                continue
            ratio = difflib.SequenceMatcher(None, ca, cb).ratio()
            if ratio >= 0.72 and (ca, cb) not in seen_pair:
                seen_pair.add((ca, cb))
                add("⚠", "权限项", f"「{a}」（岗位要求）和「{b}」（账号里）很像，可能写法不一致",
                    "确认是不是同一项权限：是的话统一写法，不然这项会被算成缺权加越权各一条")

    # 同一人同一系统多个账号
    grp = {}
    for a in accounts:
        if a["person"] is not None:
            grp.setdefault((a["person"]["no"] or a["person"]["name"], a["system"]), []).append(a)
    for (who, sysname), rows_ in grp.items():
        if len(rows_) > 1:
            nm = rows_[0]["person"]["name"]
            add("⚠", af.name, f"{nm} 在「{sysname}」有 {len(rows_)} 个账号（"
                f"{'、'.join(x['account'] or '—' for x in rows_)}）",
                "确认是不是测试号、临时号；多余的停用，避免离职时漏回收")

    order = {"✘": 0, "⚠": 1, "·": 2}
    prob.sort(key=lambda p: (order[p[0]], p[1]))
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
        print("  ".join(pad(v, widths[i]) for i, v in enumerate(r)))


# ---------- Excel ----------

def perm_columns(roles, accounts):
    order_sys, items = [], {}
    for job in roles:
        for sysname in roles[job]:
            if sysname not in order_sys:
                order_sys.append(sysname)
                items[sysname] = []
            for it in roles[job][sysname]["items"]:
                c = canon(it)
                if c not in [canon(x) for x in items[sysname]]:
                    items[sysname].append(it)
    for a in accounts:
        sysname = a["system"]
        if not sysname:
            continue
        if sysname not in order_sys:
            order_sys.append(sysname)
            items[sysname] = []
        for it in a["items"]:
            c = canon(it)
            if c not in [canon(x) for x in items[sysname]]:
                items[sysname].append(it)
    cols = [(s, it) for s in order_sys for it in items[s]]
    return cols, order_sys, items


def matrix_header(ws, r, lead, lead_width, cols, order_sys, items):
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    fill = PatternFill("solid", fgColor=HEAD_FILL)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    c0 = lead_width + 1
    for j, h in enumerate(lead, 1):
        ws.cell(r, j, h)
        ws.merge_cells(start_row=r, start_column=j, end_row=r + 1, end_column=j)
        for rr in (r, r + 1):
            ws.cell(rr, j).fill = fill
            ws.cell(rr, j).font = Font(bold=True)
            ws.cell(rr, j).alignment = center
    col = c0
    for s in order_sys:
        n = len(items[s])
        if not n:
            continue
        ws.cell(r, col, s)
        ws.merge_cells(start_row=r, start_column=col, end_row=r, end_column=col + n - 1)
        ws.cell(r, col).fill = fill
        ws.cell(r, col).font = Font(bold=True)
        ws.cell(r, col).alignment = center
        for j, it in enumerate(items[s]):
            c = ws.cell(r + 1, col + j, it)
            c.fill = fill
            c.font = Font(bold=True)
            c.alignment = center
            ws.column_dimensions[get_column_letter(col + j)].width = max(9, min(16, dw(it) + 3))
        col += n
    return col


def write_xlsx(out, roles, people, accounts, issues, cols, order_sys, items, asof, days,
               rf, pf, af):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor=HEAD_FILL)
    red = PatternFill("solid", fgColor=RED_FILL)
    yellow = PatternFill("solid", fgColor=YEL_FILL)
    green = PatternFill("solid", fgColor=GRN_FILL)
    grey = PatternFill("solid", fgColor=GREY_FILL)
    center = Alignment(horizontal="center", vertical="center")
    wb = Workbook()

    cnt = {k: sum(1 for x in issues if x["kind"] == k) for k in KIND_ORDER}
    jobs = sorted(roles)
    sysnames = [s for s in order_sys if items.get(s)]

    # 概览
    ws = wb.active
    ws.title = "概览"
    ws["A1"] = f"账号权限矩阵（基准日 {asof.isoformat()}）"
    ws["A1"].font = Font(bold=True, size=14)
    lines = [
        f"岗位 {len(jobs)} 个，系统 {len(sysnames)} 个，权限项 {len(cols)} 个；"
        f"人员 {len(people)} 人（在职 {sum(1 for p in people if p.get('kind') != 'gone')}），"
        f"账号 {len(accounts)} 个",
        f"问题合计 {len(issues)} 条：离职未回收 {cnt['离职未回收']}、越权 {cnt['越权']}、"
        f"缺权 {cnt['缺权']}、长期未登录 {cnt['长期未登录']}（超过 {days} 天没登录）",
        f"来源：{rf.name}（岗位要求，{len(roles)} 个岗位）、{pf.name}（人员）、"
        f"{af.name}（账号）",
        "怎么读：岗位矩阵里的「应」是岗位要求；人员矩阵里 ✓ = 有权限且岗位需要，"
        "越 = 有权限但岗位不需要，缺 = 岗位需要但账号没有。",
    ]
    for i, t in enumerate(lines, 2):
        ws.cell(i, 1, t)
    r = 7
    ws.cell(r, 1, "系统").font = Font(bold=True)
    ws.cell(r, 2, "应有权项").font = Font(bold=True)
    ws.cell(r, 3, "账号数").font = Font(bold=True)
    ws.cell(r, 4, "涉及人数").font = Font(bold=True)
    ws.cell(r, 5, "越权账号").font = Font(bold=True)
    ws.cell(r, 6, "缺权人员").font = Font(bold=True)
    ws.cell(r, 7, "离职未回收").font = Font(bold=True)
    ws.cell(r, 8, "长期未登录").font = Font(bold=True)
    for j, w in enumerate([16, 10, 9, 9, 10, 9, 11, 11], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    for i, s in enumerate(sysnames, r + 1):
        acc = [a for a in accounts if a["system"] == s]
        ppl = {id(a["person"]) for a in acc if a["person"] is not None}
        vals = [s, len(items[s]), len(acc), len(ppl),
                sum(1 for x in issues if x["kind"] == "越权" and x["system"] == s),
                sum(1 for x in issues if x["kind"] == "缺权" and x["system"] == s),
                sum(1 for x in issues if x["kind"] == "离职未回收" and x["system"] == s),
                sum(1 for x in issues if x["kind"] == "长期未登录" and x["system"] == s)]
        for j, v in enumerate(vals, 1):
            ws.cell(i, j, v)

    # 岗位×权限矩阵
    ws2 = wb.create_sheet("岗位×权限矩阵")
    ws2["A1"] = "岗位×系统权限矩阵：应 = 这个岗位在这个系统应有的权限"
    ws2["A1"].font = Font(bold=True, size=13)
    ws2["A2"] = f"来源：{rf.name}；一行一个岗位，权限项按系统分组"
    ws2["A2"].font = Font(size=9, color="808080")
    col_end = matrix_header(ws2, 4, ["岗位", "在岗人数"], 2, cols, order_sys, items)
    ws2.column_dimensions["A"].width = 18
    ws2.column_dimensions["B"].width = 9
    ws2.freeze_panes = "C6"
    for i, job in enumerate(jobs):
        r = 6 + i
        ws2.cell(r, 1, job).font = Font(bold=True)
        n = sum(1 for p in people if p["job"] == job and p.get("kind") != "gone")
        ws2.cell(r, 2, n).alignment = center
        for j, (s, it) in enumerate(cols):
            req = (roles.get(job) or {}).get(s)
            c = ws2.cell(r, 3 + j)
            if req is not None and canon(it) in req["canon"]:
                c.value = "应"
                c.fill = green
            c.alignment = center
    rt = 6 + len(jobs)
    ws2.cell(rt, 1, "权限项合计").font = Font(bold=True)
    for j, (s, it) in enumerate(cols):
        n = sum(1 for job in jobs if (roles.get(job) or {}).get(s)
                and canon(it) in roles[job][s]["canon"])
        ws2.cell(rt, 3 + j, n).alignment = center
    ws2.cell(rt + 1, 1, "说明：同一岗位在不同系统分行写在要求表里；矩阵只表示「岗位要求」，"
              "不代表具体某个人已经有了。").font = Font(size=9, color="808080")

    # 人员×权限矩阵
    ws3 = wb.create_sheet("人员×权限矩阵")
    ws3["A1"] = ("人员×权限矩阵：✓ 有权限且岗位需要　越 有权限但岗位不需要　"
                 "缺 岗位需要但账号没有　有 岗位没有要求表、判断不了")
    ws3["A1"].font = Font(bold=True, size=13)
    ws3["A2"] = (f"基准日 {asof.isoformat()}；离职人员整行置灰；缺权只算在职的，"
                 f"离职的看「离职未回收」；岗位没有要求表的标「有」，先补要求表再判断")
    ws3["A2"].font = Font(size=9, color="808080")
    lead = ["工号", "姓名", "部门", "岗位", "状态"]
    for j, h in enumerate(lead, 1):
        ws3.cell(4, j, h)
        ws3.merge_cells(start_row=4, start_column=j, end_row=5, end_column=j)
        ws3.cell(4, j).fill = head_fill
        ws3.cell(4, j).font = Font(bold=True)
        ws3.cell(4, j).alignment = center
    col_end = matrix_header(ws3, 4, [], 5, cols, order_sys, items)
    for j, w in enumerate([10, 10, 12, 14, 9], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w
    ws3.cell(4, col_end, "越权项")
    ws3.cell(4, col_end + 1, "缺权项")
    for j in (col_end, col_end + 1):
        ws3.cell(4, j).fill = head_fill
        ws3.cell(4, j).font = Font(bold=True)
        ws3.cell(4, j).alignment = center
        ws3.merge_cells(start_row=4, start_column=j, end_row=5, end_column=j)
    ws3.freeze_panes = "F6"
    order = {p["no"] or p["name"]: i for i, p in enumerate(people)}
    rows_p = sorted(people, key=lambda p: (p.get("kind") == "gone", order[p["no"] or p["name"]]))
    for i, p in enumerate(rows_p):
        r = 6 + i
        pk = p["no"] or p["name"]
        ws3.cell(r, 1, p["no"])
        ws3.cell(r, 2, p["name"])
        ws3.cell(r, 3, p["dept"])
        ws3.cell(r, 4, p["job"])
        ws3.cell(r, 5, p["status"] or ("在职" if p.get("kind") != "gone" else "离职"))
        for j, (s, it) in enumerate(cols):
            req = (roles.get(p["job"]) or {}).get(s)
            has = canon(it) in actual_of(pk, s, accounts)
            need = req is not None and canon(it) in req["canon"]
            c = ws3.cell(r, 6 + j)
            if p["job"] not in roles:
                if has:
                    c.value = "有"
                    c.fill = grey
            elif has and need:
                c.value = "✓"
                c.fill = green
            elif has:
                c.value = "越"
                c.fill = red
            elif need and p.get("kind") != "gone":
                c.value = "缺"
                c.fill = yellow
            c.alignment = center
        ov = sum(1 for x in issues if x["kind"] == "越权" and (x["no"] or x["name"]) == pk)
        ms = sum(1 for x in issues if x["kind"] == "缺权" and (x["no"] or x["name"]) == pk)
        ws3.cell(r, col_end, ov).alignment = center
        ws3.cell(r, col_end + 1, ms).alignment = center
        if p.get("kind") == "gone":
            for j in range(1, col_end + 2):
                if ws3.cell(r, j).fill.fgColor.rgb in ("00000000", None):
                    ws3.cell(r, j).fill = grey

    # 人员汇总
    ws4 = wb.create_sheet("人员汇总")
    ws4["A1"] = "人员汇总：一人一行"
    ws4["A1"].font = Font(bold=True, size=13)
    head = ["工号", "姓名", "部门", "岗位", "状态", "账号数", "权限项数", "越权", "缺权",
            "离职未回收", "长期未登录", "提示"]
    for j, h in enumerate(head, 1):
        c = ws4.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
    for j, w in enumerate([10, 10, 13, 14, 9, 8, 9, 7, 7, 11, 11, 30], 1):
        ws4.column_dimensions[get_column_letter(j)].width = w
    ws4.freeze_panes = "C4"
    for i, p in enumerate(rows_p):
        r = 4 + i
        pk = p["no"] or p["name"]
        mine = [a for a in accounts if a["person"] is p]
        perms = set()
        for a in mine:
            for it in a["items"]:
                perms.add(canon(it))
        ov = sum(1 for x in issues if x["kind"] == "越权" and (x["no"] or x["name"]) == pk)
        ms = sum(1 for x in issues if x["kind"] == "缺权" and (x["no"] or x["name"]) == pk)
        gr = sum(1 for x in issues if x["kind"] == "离职未回收" and (x["no"] or x["name"]) == pk)
        lg = sum(1 for x in issues if x["kind"] == "长期未登录" and (x["no"] or x["name"]) == pk)
        tips = []
        if gr:
            tips.append("离职账号要停用")
        if ov:
            tips.append("有岗位不要的权限")
        if ms:
            tips.append("岗位要求没授全")
        if lg:
            tips.append("长期没登录")
        vals = [p["no"], p["name"], p["dept"], p["job"],
                p["status"] or ("在职" if p.get("kind") != "gone" else "离职"),
                len(mine), len(perms), ov, ms, gr, lg, "；".join(tips)]
        for j, v in enumerate(vals, 1):
            c = ws4.cell(r, j, v)
            if j >= 6:
                c.alignment = center
        if p.get("kind") == "gone":
            for j in range(1, len(head) + 1):
                ws4.cell(r, j).fill = grey
        if gr:
            ws4.cell(r, 10).fill = red

    # 问题清单
    ws5 = wb.create_sheet("问题清单")
    ws5["A1"] = f"问题清单（基准日 {asof.isoformat()}）：{len(issues)} 条"
    ws5["A1"].font = Font(bold=True, size=13)
    head = ["序号", "优先级", "类型", "系统", "工号", "姓名", "部门", "岗位", "账号",
            "权限项", "说明", "建议"]
    for j, h in enumerate(head, 1):
        c = ws5.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
    for j, w in enumerate([5, 7, 11, 14, 9, 10, 12, 14, 14, 34, 44, 44], 1):
        ws5.column_dimensions[get_column_letter(j)].width = w
    ws5.freeze_panes = "D4"
    for i, x in enumerate(issues, 1):
        r = 3 + i
        vals = [i, x["priority"], x["kind"], x["system"], x["no"], x["name"], x["dept"],
                x["job"], x["account"], "、".join(x["items"]), x["detail"], x["action"]]
        for j, v in enumerate(vals, 1):
            c = ws5.cell(r, j, v)
            if j in (10, 11, 12):
                c.alignment = Alignment(wrap_text=True, vertical="top")
            elif j in (1, 2, 3):
                c.alignment = center
        if x["kind"] == "离职未回收":
            ws5.cell(r, 2).fill = red
        elif x["kind"] in ("越权", "缺权"):
            ws5.cell(r, 2).fill = yellow
    if not issues:
        ws5.cell(4, 1, "·")
        ws5.cell(4, 3, "没查出问题")

    # 按系统、按部门汇总
    ws6 = wb.create_sheet("按系统按部门")
    ws6["A1"] = "按系统汇总"
    ws6["A1"].font = Font(bold=True, size=13)
    head = ["系统", "应有权项", "账号数", "涉及人数", "越权账号", "缺权人员", "离职未回收", "长期未登录"]
    for j, h in enumerate(head, 1):
        c = ws6.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
    for i, s in enumerate(sysnames):
        r = 4 + i
        acc = [a for a in accounts if a["system"] == s]
        vals = [s, len(items[s]), len(acc), len({id(a["person"]) for a in acc if a["person"]}),
                sum(1 for x in issues if x["kind"] == "越权" and x["system"] == s),
                sum(1 for x in issues if x["kind"] == "缺权" and x["system"] == s),
                sum(1 for x in issues if x["kind"] == "离职未回收" and x["system"] == s),
                sum(1 for x in issues if x["kind"] == "长期未登录" and x["system"] == s)]
        for j, v in enumerate(vals, 1):
            ws6.cell(r, j, v)
    r2 = 4 + len(sysnames) + 2
    ws6.cell(r2, 1, "按部门汇总").font = Font(bold=True, size=13)
    head = ["部门", "账号数", "人数", "越权账号", "缺权人员", "离职未回收", "长期未登录"]
    for j, h in enumerate(head, 1):
        c = ws6.cell(r2 + 1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
    depts = list(dict.fromkeys([p["dept"] or "（没写部门）" for p in people]))
    for i, d in enumerate(depts):
        r = r2 + 2 + i
        ps = [p for p in people if (p["dept"] or "（没写部门）") == d]
        ids = {id(p) for p in ps}
        acc = [a for a in accounts if a["person"] is not None and id(a["person"]) in ids]
        vals = [d, len(acc), len(ps),
                sum(1 for x in issues if x["kind"] == "越权" and id_of(x, people) in ids),
                sum(1 for x in issues if x["kind"] == "缺权" and id_of(x, people) in ids),
                sum(1 for x in issues if x["kind"] == "离职未回收" and id_of(x, people) in ids),
                sum(1 for x in issues if x["kind"] == "长期未登录" and id_of(x, people) in ids)]
        for j, v in enumerate(vals, 1):
            ws6.cell(r, j, v)
    for j, w in enumerate([16, 10, 9, 9, 10, 9, 11, 11], 1):
        ws6.column_dimensions[get_column_letter(j)].width = w
    wb.save(str(out))


def actual_of(pk, sysname, accounts):
    out = set()
    for a in accounts:
        p = a["person"]
        if p is None:
            continue
        if (p["no"] or p["name"]) == pk and a["system"] == sysname:
            for it in a["items"]:
                out.add(canon(it))
    return out


def id_of(issue, people):
    for p in people:
        if (p["no"] or p["name"]) == (issue["no"] or issue["name"]):
            return id(p)
    return None


# ---------- 工单 ----------

def write_workorder(out, issues, asof):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    ws = wb.active
    ws.title = "回收工单"
    ws["A1"] = f"权限回收工单（基准日 {asof.isoformat()}）"
    ws["A1"].font = Font(bold=True, size=14)
    ws["A2"] = ("只列要回收、停用的：离职未回收、越权、长期未登录。缺权是补权，在问题清单里，"
                "不走回收流程。")
    ws["A2"].font = Font(size=9, color="808080")
    head = ["序号", "优先级", "类型", "系统", "账号", "姓名", "工号", "部门", "原因",
            "建议操作", "经办人", "完成日期", "状态"]
    for j, h in enumerate(head, 1):
        c = ws.cell(4, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        c.alignment = Alignment(horizontal="center")
    for j, w in enumerate([5, 7, 11, 14, 16, 10, 9, 12, 44, 40, 9, 11, 9], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C5"
    todo = [x for x in issues if x["kind"] in ("离职未回收", "越权", "长期未登录")]
    for i, x in enumerate(todo, 1):
        r = 4 + i
        vals = [i, x["priority"], x["kind"], x["system"], x["account"], x["name"], x["no"],
                x["dept"], x["detail"] + ("；涉及：" + "、".join(x["items"]) if x["items"] else ""),
                x["action"], "", "", "待处理"]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            if j in (9, 10):
                c.alignment = Alignment(wrap_text=True, vertical="top")
            elif j in (1, 2, 3, 13):
                c.alignment = Alignment(horizontal="center")
        if x["priority"] == "高":
            ws.cell(r, 2).fill = PatternFill("solid", fgColor=RED_FILL)
    if not todo:
        ws.cell(5, 1, "·")
        ws.cell(5, 4, "没有要回收的账号")
    wb.save(str(out))


# ---------- Markdown ----------

def write_md(out, issues, people, accounts, roles, asof, days, rf, pf, af):
    cnt = {k: sum(1 for x in issues if x["kind"] == k) for k in KIND_ORDER}
    lines = ["# 账号权限问题清单", "",
             f"基准日 {asof.isoformat()}　｜　人员 {len(people)} 人，账号 {len(accounts)} 个，"
             f"岗位要求 {len(roles)} 个岗位",
             "",
             f"问题 {len(issues)} 条：离职未回收 {cnt['离职未回收']}、越权 {cnt['越权']}、"
             f"缺权 {cnt['缺权']}、长期未登录 {cnt['长期未登录']}（超过 {days} 天没登录）。",
             ""]
    for kind, title, note in (
            ("离职未回收", "一、离职未回收（马上做）",
             "离职日期已过或状态是离职，账号和权限还在。先把账号停用，再按离职交接转移邮件和文件。"),
            ("越权", "二、越权（有权限但岗位不需要）",
             "账号权限超出了岗位要求。按最小权限原则移除，保留岗位确实需要的部分。"),
            ("缺权", "三、缺权（岗位需要但没有）",
             "岗位要求有、账号里没有。补授前先确认这个人确实在这个岗位、确实需要这项权限。"),
            ("长期未登录", "四、长期未登录", "账号长期没人用，要么停用，要么确认是谁在用。")):
        lines += [f"## {title}", "", note, ""]
        rows = [x for x in issues if x["kind"] == kind]
        if not rows:
            lines += ["没有。", ""]
            continue
        lines += ["| # | 优先级 | 系统 | 工号 | 姓名 | 部门 | 岗位 | 账号 | 权限项 | 说明 | 建议 |",
                  "|---|---|---|---|---|---|---|---|---|---|---|"]
        for i, x in enumerate(rows, 1):
            lines.append(f"| {i} | {x['priority']} | {x['system']} | {x['no']} | {x['name']} | "
                         f"{x['dept']} | {x['job']} | {x['account']} | "
                         f"{'、'.join(x['items']) or '—'} | {x['detail']} | {x['action']} |")
        lines.append("")
    lines += ["## 五、怎么用", "",
              "1. 离职未回收先做：账号停用比删权限更稳，邮件和共享文件按交接清单转移。",
              "2. 越权按最小权限处理：一次只改一个系统，改完让本人在系统里确认还能正常干活。",
              "3. 缺权补授前确认岗位和审批：别把「临时帮忙」的权限长期授出去。",
              "4. 长期未登录的先问本人：停用后有人找来说明还要用，再按流程恢复并降权。",
              "5. 每季度拿这三张表重跑一遍，看越权和离职未回收有没有反弹。",
              "", "## 六、口径", "",
              DISCLAIM, ""]
    out.write_text("\n".join(lines), encoding="utf-8")


# ---------- 命令 ----------

def load(a):
    rf = hk.need_file(a.roles, ".xlsx", ".xlsm", ".csv", ".xls")
    pf = hk.need_file(a.people, ".xlsx", ".xlsm", ".csv", ".xls")
    af = hk.need_file(a.accounts, ".xlsx", ".xlsm", ".csv", ".xls")
    rrows, rsheet = read_book(rf, getattr(a, "sheet_roles", None), ROLE_ALIASES, ROLE_ORDER,
                              ("job", "system", "perm"))
    prows, psheet = read_book(pf, getattr(a, "sheet_people", None), PEOPLE_ALIASES, PEOPLE_ORDER,
                              ("name", "job"))
    arows, asheet = read_book(af, getattr(a, "sheet_accounts", None), ACC_ALIASES, ACC_ORDER,
                              ("account", "system", "perm"))
    hr, cr = find_header(rrows, ROLE_ALIASES, ROLE_ORDER, ("job", "system", "perm"))
    hp, cp = find_header(prows, PEOPLE_ALIASES, PEOPLE_ORDER, ("name", "job"))
    ha, ca = find_header(arows, ACC_ALIASES, ACC_ORDER, ("account", "system", "perm"))
    if hr is None or not {"job", "system", "perm"} <= set(cr):
        raise hk.UserError("岗位权限要求表里没认全列：需要「岗位」「系统」「应有权项」三列")
    if hp is None or "name" not in cp or "job" not in cp:
        raise hk.UserError("人员岗位表里没认出「姓名」或「岗位」列：表头写 姓名 / 岗位")
    if ha is None or "account" not in ca or "system" not in ca or "perm" not in ca:
        raise hk.UserError("账号权限清单里没认全列：需要「系统」「账号」「实际权限项」")
    roles_rows = parse_roles(rrows, hr, cr)
    people = parse_people(prows, hp, cp)
    if not people:
        raise hk.UserError("人员岗位表里一个人也没读到：检查表头下面有没有数据")
    accounts = parse_accounts(arows, ha, ca, people)
    if not roles_rows:
        raise hk.UserError("岗位权限要求表是空的：先写岗位、系统、应有权项")
    return {"rf": rf, "pf": pf, "af": af, "cr": cr, "cp": cp, "ca": ca,
            "roles_rows": roles_rows, "people": people, "accounts": accounts}


def base_date(a):
    if getattr(a, "asof", None):
        d = parse_date(a.asof)
        if d is None:
            raise hk.UserError("--asof 要写成 2026-12-05 这样")
        return d
    return date.today()


def prepare(a):
    d = load(a)
    asof = base_date(a)
    roles, order_sys, items = build_roles(d["roles_rows"])
    role_with_literals(roles)
    for p in d["people"]:
        p["kind"] = status_kind(p["status"], p["leave"], asof)
    issues, actual, _ = analyse(roles, d["people"], d["accounts"], asof, a.days)
    prob = validate(d["roles_rows"], d["people"], d["accounts"], d["cr"], d["cp"], d["ca"],
                    d["rf"], d["pf"], d["af"])
    cols, order_sys, items = perm_columns(roles, d["accounts"])
    return d, roles, order_sys, items, cols, issues, prob, asof


def cmd_matrix(a):
    if a.days < 1:
        raise hk.UserError("--days 要填大于 0 的天数（默认 90）")
    d, roles, order_sys, items, cols, issues, prob, asof = prepare(a)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(out_dir / "权限矩阵.xlsx")
    wo = hk.new_path(out_dir / "权限回收工单.xlsx")
    md = hk.new_path(out_dir / "问题清单.md")

    write_xlsx(xls, roles, d["people"], d["accounts"], issues, cols, order_sys, items, asof,
               a.days, d["rf"], d["pf"], d["af"])
    write_workorder(wo, issues, asof)
    write_md(md, issues, d["people"], d["accounts"], roles, asof, a.days,
             d["rf"], d["pf"], d["af"])

    cnt = {k: sum(1 for x in issues if x["kind"] == k) for k in KIND_ORDER}
    jobs = sorted(roles)
    bad = [p for p in prob if p[0] == "✘"]

    print(f"读表：{d['rf'].name}（岗位要求 {len(d['roles_rows'])} 行）、"
          f"{d['pf'].name}（人员 {len(d['people'])} 人）、"
          f"{d['af'].name}（账号 {len(d['accounts'])} 个）")
    print(f"岗位 {len(jobs)} 个：{'、'.join(jobs)}")
    print(f"系统 {len([s for s in order_sys if items.get(s)])} 个，权限项 {len(cols)} 个；"
          f"基准日 {asof.isoformat()}，长期未登录阈值 {a.days} 天")
    print(f"\n一、问题合计 {len(issues)} 条：离职未回收 {cnt['离职未回收']}、越权 {cnt['越权']}、"
          f"缺权 {cnt['缺权']}、长期未登录 {cnt['长期未登录']}")
    rows = [[x["kind"], x["system"], x["name"], x["account"], "、".join(x["items"]) or "—"]
            for x in issues[:12]]
    if rows:
        print_table(["类型", "系统", "姓名", "账号", "涉及权限"], rows)
    if len(issues) > 12:
        print(f"（还有 {len(issues) - 12} 条，见问题清单）")

    print(f"\n数据检查：✘ {len(bad)} 条，⚠ {sum(1 for p in prob if p[0] == '⚠')} 条"
          + ("（先跑 check 看怎么改）" if bad else ""))
    print("\n已生成：")
    print(f"  {xls}")
    print("    6 张表：概览、岗位×权限矩阵（应，着色）、人员×权限矩阵（✓ 越 缺，着色）、"
          "人员汇总、问题清单、按系统按部门")
    print(f"  {wo}")
    print(f"    {sum(1 for x in issues if x['kind'] in ('离职未回收', '越权', '长期未登录'))} 条"
          "回收/停用工单：系统、账号、姓名、原因、建议操作")
    print(f"  {md}")
    print("    按离职未回收、越权、缺权、长期未登录四类列出，每条带建议")
    return 0


def cmd_check(a):
    d, roles, order_sys, items, cols, issues, prob, asof = prepare(a)
    bad = [p for p in prob if p[0] == "✘"]
    warn = [p for p in prob if p[0] == "⚠"]

    print(f"权限数据检查：{d['rf'].name}（{len(d['roles_rows'])} 行）+ "
          f"{d['pf'].name}（{len(d['people'])} 人）+ {d['af'].name}（{len(d['accounts'])} 个账号）")
    print(f"岗位 {len(roles)} 个，系统 {len(order_sys)} 个，权限项 {len(cols)} 个，"
          f"基准日 {asof.isoformat()}\n")

    def dump(items_, tag, head):
        if not items_:
            print(f"{tag} {head}（0）")
            return
        print(f"{tag} {head}（{len(items_)}）")
        for i, (lv, where, what, fix) in enumerate(items_, 1):
            print(f"  {i}. {where}　{what}")
            print(f"     怎么改：{fix}")

    dump(bad, "✘", "必须改：不改的话越权和缺权都算不准")
    print()
    dump(warn, "⚠", "留意：数据缺口和写法问题")
    print(f"\n合计：✘ {len(bad)} 条，⚠ {len(warn)} 条")
    if bad:
        print("先把 ✘ 改掉，再跑 matrix；岗位没有要求表的最要紧，那个岗位的人会被整段跳过。")
    else:
        print("✘ 没有；可以跑 matrix 出权限矩阵、回收工单和问题清单。")
    return 0


# ---------- 示例 ----------

def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    today = date.today()
    leave = today - timedelta(days=66)
    old_login = today - timedelta(days=199)

    roles = [
        ["财务专员", "财务系统", "凭证录入、报表查看"],
        ["财务专员", "报销系统", "报销审批"],
        ["出纳", "财务系统", "凭证查询、报表查看"],
        ["销售代表", "报销系统", "报销申请"],
    ]
    people = [
        ["A101", "张敏", "财务部", "财务专员", "在职", None],
        ["A102", "李强", "财务部", "出纳", "在职", None],
        ["A103", "王芳", "销售部", "销售代表", "在职", None],
        ["A104", "赵磊", "财务部", "财务专员", "已离职", leave],
        ["A105", "陈静", "销售部", "销售代表", "在职", None],
    ]
    accounts = [
        ["A101", "张敏", "财务系统", "zhangmin", "凭证录入", today - timedelta(days=7)],
        ["A101", "张敏", "报销系统", "zm_bx", "报销审批", today - timedelta(days=5)],
        ["A102", "李强", "财务系统", "liqiang", "凭证查询、报表查看、凭证录入",
         today - timedelta(days=4)],
        ["A103", "王芳", "报销系统", "wangfang", "报销申请", today - timedelta(days=10)],
        ["A104", "赵磊", "财务系统", "zhaolei", "凭证录入、报表查看", leave - timedelta(days=10)],
        ["A105", "陈静", "报销系统", "chenjing", "报销申请", old_login],
    ]

    out_dir = Path(a.out).expanduser() if getattr(a, "out", None) else Path.cwd()
    if out_dir.suffix.lower() == ".xlsx":
        out_dir = out_dir.parent
    rp = hk.new_path(out_dir / "岗位权限要求.xlsx")
    pp = hk.new_path(out_dir / "人员岗位表.xlsx")
    ap = hk.new_path(out_dir / "账号权限清单.xlsx")

    for path, title, head, rows, sheet, date_cols in (
            (rp, "示例岗位权限要求表（岗位、系统、应有权项都是编的）",
             ["岗位", "系统", "应有权项"], roles, "岗位权限", []),
            (pp, "示例人员岗位表（5 人，含 1 个已离职）",
             ["工号", "姓名", "部门", "岗位", "在职状态", "离职日期"], people, "人员岗位", [6]),
            (ap, "示例账号权限清单（和人员表配套；故意留了越权、缺权、离职未回收、长期未登录）",
             ["工号", "姓名", "系统", "账号", "实际权限项", "最后登录日期"], accounts,
             "账号权限", [6])):
        wb = Workbook()
        ws = wb.active
        ws.title = sheet
        ws["A1"] = title
        ws["A1"].font = Font(bold=True, size=12)
        for j, h in enumerate(head, 1):
            c = ws.cell(2, j, h)
            c.font = Font(bold=True)
            c.fill = PatternFill("solid", fgColor=HEAD_FILL)
            c.alignment = Alignment(horizontal="center")
        for i, row in enumerate(rows, 3):
            for j, v in enumerate(row, 1):
                c = ws.cell(i, j, v)
                if j in date_cols:
                    c.number_format = "yyyy-mm-dd"
        for j, w in enumerate([15, 14, 13, 22, 13, 14], 1):
            ws.column_dimensions[get_column_letter(j)].width = w
        ws.freeze_panes = "A3"
        wb.save(str(path))

    print(f"已存：{rp}（{len(roles)} 行）")
    print(f"      {pp}（{len(people)} 人）")
    print(f"      {ap}（{len(accounts)} 个账号）")
    print("3 个岗位、5 个人、2 个系统（财务系统、报销系统），故意做了 4 处问题：")
    print(f"  1. 越权：李强（出纳）在财务系统多了一项「凭证录入」，出纳只要凭证查询和报表查看")
    print(f"  2. 缺权：张敏（财务专员）在财务系统只有「凭证录入」，少了「报表查看」")
    print(f"  3. 离职未回收：赵磊已离职（{leave.isoformat()}），财务系统账号 zhaolei 还在")
    print(f"  4. 长期未登录：陈静报销系统账号最后登录 {old_login.isoformat()}，"
          f"已经 {(today - old_login).days} 天")
    print("\n接着跑：check 岗位权限要求.xlsx 人员岗位表.xlsx 账号权限清单.xlsx")
    print("        matrix 岗位权限要求.xlsx 人员岗位表.xlsx 账号权限清单.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读三张权限表、能写权限矩阵和回收工单")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="pm.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("matrix", help="出权限矩阵 Excel、回收工单和问题清单 Markdown")
    c.add_argument("roles", help="岗位权限要求表")
    c.add_argument("people", help="人员岗位表")
    c.add_argument("accounts", help="账号权限清单")
    c.add_argument("--sheet-roles", help="岗位要求表用哪张工作表")
    c.add_argument("--sheet-people", help="人员岗位表用哪张工作表")
    c.add_argument("--sheet-accounts", help="账号清单用哪张工作表")
    c.add_argument("--days", type=int, default=DFL_DAYS, help="多少天没登录算长期未登录（默认 90）")
    c.add_argument("--asof", help="按哪天算（默认今天）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("check", help="查三张表：岗位没要求表、工号重复、权限项写法、离职日期")
    c.add_argument("roles")
    c.add_argument("people")
    c.add_argument("accounts")
    c.add_argument("--sheet-roles")
    c.add_argument("--sheet-people")
    c.add_argument("--sheet-accounts")
    c.add_argument("--days", type=int, default=DFL_DAYS)
    c.add_argument("--asof")
    c = s.add_parser("sample", help="造示例三张表：3 岗位、5 人、2 系统，故意留 4 处问题")
    c.add_argument("--out", help="存到哪个目录")
    return hk.run(p, {"matrix": cmd_matrix, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
