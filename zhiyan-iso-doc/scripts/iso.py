"""体系文件台账：读文件清单（文件名、层级、所属部门、现行版本、发布日期、发放范围、状态），
按层级编文件号和版本号，查编号重复、版本不连续、发布日期早于上一版、发放范围空、作废文件仍标有效、
文件名不合规、同一编号不同文件名；出受控文件台账 Excel、文件清单 Word 和版本变更说明 Markdown。
compare 子命令对比新旧两版清单，列出新增、删除、改版、改名、重编号。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from pathlib import Path

import hk_route as hk

LAYERS = ("手册", "程序文件", "作业指导书", "记录表单")
LAYER_OTHER = "其他"
LAYER_ALIAS = {
    "手册": ("质量手册", "管理手册", "手册层", "一级文件", "方针目标"),
    "程序文件": ("程序", "程序书", "二阶文件", "二级文件", "程序文件层"),
    "作业指导书": ("作业指导", "作业文件", "指导书", "操作规程", "sop", "三阶文件", "三级文件"),
    "记录表单": ("记录", "表单", "表格", "记录表格", "四阶文件", "四级文件", "记录表"),
}
LAYER_MAP = {c: c for c in LAYERS}
for _c, _als in LAYER_ALIAS.items():
    for _a in _als:
        LAYER_MAP[_a] = _c
LAYER_MAP[LAYER_OTHER] = LAYER_OTHER
LAYER_MAP["其它"] = LAYER_OTHER

DEFAULT_PREFIX = {"手册": "QM", "程序文件": "PD", "作业指导书": "WI", "记录表单": "RF",
                  LAYER_OTHER: "QT"}

STATUSES = ("有效", "作废", "待发布")
STATUS_ALIAS = {
    "有效": ("有效", "现行", "在用", "受控", "已发布", "执行"),
    "作废": ("作废", "废止", "失效", "已作废", "已废止", "停用", "回收"),
    "待发布": ("待发布", "未发布", "拟定", "草稿", "审核中", "报批中", "待生效"),
}
STATUS_MAP = {s: s for s in STATUSES}
for _s, _als in STATUS_ALIAS.items():
    for _a in _als:
        STATUS_MAP[_a] = _s

ALIASES = {
    "fname": ("文件名", "文件名称", "文件", "名称", "文件全名", "文档名"),
    "layer": ("层级", "文件层级", "文件类别", "类别", "文件层次", "层级类别", "文件等级"),
    "dept": ("所属部门", "部门", "主管部门", "编制部门", "归口部门", "文件所属部门"),
    "ver": ("现行版本", "版本", "版本号", "当前版本", "版本代号"),
    "pub": ("发布日期", "生效日期", "实施日期", "发布日", "批准日期"),
    "scope": ("发放范围", "发放部门", "分发范围", "发放对象", "持有部门", "受控发放范围"),
    "status": ("状态", "文件状态", "受控状态", "现行状态"),
}
ORDER = ["fname", "layer", "dept", "ver", "pub", "scope", "status"]
ROLE_NAME = {"fname": "文件名", "layer": "层级", "dept": "所属部门", "ver": "现行版本",
             "pub": "发布日期", "scope": "发放范围", "status": "状态"}

EXCLUDE = ("合计", "小计", "总计", "备注", "说明", "序号")

BAD_CHARS = '\\/:*?"<>|'

NO_RE = re.compile(r"^\s*([A-Za-z]{1,4})\s*[-－—–_]\s*(\d{1,3})(?:\s*[-－—–_]\s*\d{1,3})?\s*")
FVER_RE = re.compile(r"(?:[\s_\-－–]*第?\s*([A-Za-z])\s*版|[\s_\-－–]+([A-Za-z]))\s*$")
GOOD_NAME_RE = re.compile(r"^(?:[A-Za-z]{1,4}[-－—–_]\d{1,3}\s+)?[^\\/:*?\"<>|]+[_\-－–][A-Za-z]版?$")


# ---------- 表头 ----------

def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def detect_columns(headers, aliases=ALIASES, order=ORDER, exclude=EXCLUDE):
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


def find_header(rows):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r)
        score = len(cols) + 3 * (1 if "fname" in cols else 0) + 2 * (1 if "ver" in cols else 0)
        if score > best[0]:
            best = (score, i, cols)
    return best[1], best[2]


def load_table(f, sheet=None):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet；Excel 才需要指定表名")
        text = hk.read_text(f)
        head = text[:4000]
        delim = "\t" if head.count("\t") > head.count(",") else ","
        import csv
        import io
        rows = [list(r) for r in csv.reader(io.StringIO(text), delimiter=delim)]
        hrow, cols = find_header(rows)
        if hrow is None or "fname" not in cols:
            raise hk.UserError("没认出「文件名」列：表头写上 文件名 / 文件名称，放在前几行")
        return rows, "CSV", hrow, cols
    if suffix == ".xls":
        raise hk.UserError("老的 .xls 打不开：用 Excel 或 WPS 打开，另存为 .xlsx 再跑")
    try:
        from openpyxl import load_workbook
        wb = load_workbook(str(f), data_only=True, read_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"这个 Excel 打不开（{type(e).__name__}）：确认没加密、不是 .xls 改了后缀")
    try:
        names = [sheet] if sheet else list(wb.sheetnames)
        if sheet and sheet not in wb.sheetnames:
            raise hk.UserError(f"没有叫「{sheet}」的表；这个文件里有：{'、'.join(wb.sheetnames)}")
        best = None
        for name in names:
            rows = [list(r) for r in wb[name].iter_rows(values_only=True)]
            if not rows:
                continue
            hrow, cols = find_header(rows[:20000])
            if hrow is None:
                continue
            score = len(cols) + 3 * (1 if "fname" in cols else 0)
            if best is None or score > best[0]:
                best = (score, name, rows, hrow, cols)
        if best is None:
            raise hk.UserError(f"这个 Excel 是空的：{f.name}")
        return best[2], best[1], best[3], best[4]
    finally:
        wb.close()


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


def fmt_d(d):
    return "" if d is None else d.isoformat()


# ---------- 版本和编号 ----------

def norm_ver(raw):
    """A / A版 / 第A版 / A/0 → A；1.0 / V2 → A、B（数字按 1=A、2=B）"""
    s = str(raw or "").strip().replace("　", " ")
    if not s:
        return ""
    s = re.sub(r"^第\s*", "", s)
    s = re.sub(r"\s*版$", "", s)
    s = s.strip().upper()
    if re.fullmatch(r"[A-Z]", s):
        return s
    m = re.fullmatch(r"([A-Z])\s*[/\-]\s*\d+", s)
    if m:
        return m.group(1)
    m = re.fullmatch(r"V?(\d+)(?:\.0+)?", s)
    if m:
        n = int(m.group(1))
        if 1 <= n <= 26:
            return chr(64 + n)
    return ""


def vk(ver):
    return (ord(ver) - 64) if ver else 0


def split_name(fname):
    """文件名拆成（编号, 名称, 文件名里的版本）。编号和版本都可以没有。"""
    raw = str(fname or "").strip()
    stem = Path(raw).stem if Path(raw).suffix else raw
    num = ""
    m = NO_RE.match(stem)
    if m:
        num = f"{m.group(1).upper()}-{int(m.group(2)):02d}"
        stem = stem[m.end():]
    ver = ""
    m = FVER_RE.search(stem)
    if m:
        ver = (m.group(1) or m.group(2) or "").upper()
        stem = stem[:m.start()]
    return num, stem.strip(" _-－–"), ver


def parse_docs(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        fname = str(g("fname") or "").strip()
        if not fname or fname.startswith(("合计", "小计", "总计")):
            continue
        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        rec = {"row": i + 1, "fname": fname, "bad": []}
        layer_raw = str(g("layer") or "").strip()
        rec["layer_raw"] = layer_raw
        rec["layer"] = LAYER_MAP.get(layer_raw) or LAYER_MAP.get(norm(layer_raw), "")
        rec["dept"] = str(g("dept") or "").strip()
        rec["ver_raw"] = str(g("ver") or "").strip()
        rec["ver"] = norm_ver(rec["ver_raw"])
        rec["pub_raw"] = g("pub")
        rec["pub"] = parse_date(g("pub"))
        rec["scope"] = str(g("scope") or "").strip()
        rec["status_raw"] = str(g("status") or "").strip()
        rec["status"] = STATUS_MAP.get(rec["status_raw"]) or STATUS_MAP.get(norm(rec["status_raw"]), "")
        num, base, fver = split_name(fname)
        rec["num_explicit"] = num
        rec["num"] = num
        rec["num_auto"] = not num
        rec["base"] = base or Path(fname).stem
        rec["fver"] = fver
        rec["has_ext"] = bool(Path(fname).suffix)
        if str(rec["pub_raw"] if rec["pub_raw"] is not None else "").strip() and rec["pub"] is None:
            rec["bad"].append(("pub", str(rec["pub_raw"]).strip()))
        out.append(rec)
    return out


def assign_numbers(docs, prefixes):
    used = {}
    for d in docs:
        if d["num_explicit"]:
            p, n = d["num_explicit"].split("-")
            used.setdefault(p, set()).add(int(n))
    for d in docs:
        if d["num_explicit"]:
            continue
        p = prefixes.get(d["layer"] or LAYER_OTHER, "QT")
        n = 1
        while n in used.setdefault(p, set()):
            n += 1
        d["num"] = f"{p}-{n:02d}"
        used[p].add(n)
        d["num_auto"] = True


def group(docs):
    g = {}
    for d in docs:
        g.setdefault(d["num"], []).append(d)
    for k in g:
        g[k].sort(key=lambda x: (vk(x["ver"]), x["row"]))
    return g


# ---------- 检查 ----------

def problems(docs, groups, prefixes, today):
    prob = []

    def add(lv, doc, what, fix, row=None):
        prob.append({"lv": lv, "doc": doc, "row": row or (doc or {}).get("row", 0),
                     "what": what, "fix": fix})

    def bad_role(d, role):
        return any(b[0] == role for b in d["bad"])

    for d in docs:
        fname = d["fname"]
        if not d["layer"]:
            add("✘", d, f"层级写的是「{d['layer_raw'] or '空'}」，认不出",
                "层级写：手册、程序文件、作业指导书、记录表单；不属于这四类的写「其他」")
        if not d["ver"]:
            add("✘", d, f"版本认不出：{d['ver_raw'] or '空着'}",
                "版本写 A / B / C（也认 A版、第A版、1.0 这种，数字按 1=A）；"
                "一份文件一个版本号，别写「最新」「现行」")
        if not d["pub"]:
            if not d["bad"]:
                add("⚠", d, "没填发布日期", "补上发布日期：版本先后和改版顺序都要靠它核对")
        for role, raw in d["bad"]:
            add("✘", d, f"发布日期认不出：{raw}",
                "改成 2025-06-01 这样（或 Excel 日期格式、2025年6月1日、20250601）")
        if not d["scope"]:
            add("⚠", d, "发放范围空着", "补上这份文件发给谁（部门或「全公司」）；发放签收表按这一列生成")
        if not d["status"]:
            add("✘", d, f"状态写的是「{d['status_raw'] or '空'}」，认不出",
                "状态只能写：有效、作废、待发布")
        if any(ch in fname for ch in BAD_CHARS):
            add("✘", d, "文件名里有不能用在文件名里的字符（\\ / : * ? \" < > |）",
                "去掉这些字符，用「PD-01 文件控制程序_B.docx」这种写法")
        if not d["has_ext"]:
            add("⚠", d, "文件名没有扩展名", "补上扩展名（.docx / .pdf / .xlsx），清单里一看就知道是什么文件")
        if not d["fver"]:
            add("⚠", d, "文件名里没有版本标记",
                "按「PD-01 文件控制程序_B.docx」改：编号 + 名称 + _版本；清单和实际文件对不上时最容易发错版本")
        elif d["ver"] and d["fver"] != d["ver"]:
            add("✘", d, f"文件名里是 {d['fver']} 版，版本列写的是 {d['ver']} 版",
                "以实际文件为准统一：要么改文件名，要么改版本列；改完重新跑一遍")
        if d["num_explicit"]:
            p = d["num_explicit"].split("-")[0]
            want = prefixes.get(d["layer"] or LAYER_OTHER, "QT")
            if p != want:
                add("⚠", d, f"编号前缀 {p} 和层级「{d['layer'] or '未知'}」（{want}）对不上",
                    "同一层级的文件用同一个前缀：改文件名，或者把层级改对")
        if d["status"] == "待发布" and d["pub"] and d["pub"] <= today:
            add("⚠", d, f"状态是待发布，发布日期 {fmt_d(d['pub'])} 已经过了",
                "已经发布的把状态改成「有效」；还没发的把发布日期改到计划发布日")

    for num, ds in sorted(groups.items()):
        # 同一编号 + 同一版本
        byver = {}
        for d in ds:
            byver.setdefault(d["ver"], []).append(d)
        for ver, same in byver.items():
            if len(same) > 1:
                rows = "、".join(str(x["row"]) for x in same)
                add("✘", same[0], f"编号 {num} 的 {ver or '空'} 版出现了 {len(same)} 次（第 {rows} 行）",
                    "同一份文件一个版本只留一行：删掉重复行；真要保留历史版本，版本号不能一样", row=same[0]["row"])
        # 同一编号不同文件名
        bases = {}
        for d in ds:
            bases.setdefault(d["base"], []).append(d)
        if len(bases) > 1:
            names = "、".join(sorted(bases))
            add("✘", ds[0], f"编号 {num} 用在 {len(bases)} 个不同文件上：{names}",
                "一个编号只能对一份文件：给新文件另编一个号，或者把名称统一")
        # 版本连续性
        vers = sorted({d["ver"] for d in ds if d["ver"]}, key=vk)
        if len(vers) >= 2:
            top = vk(vers[-1])
            have = {vk(v) for v in vers}
            miss = [chr(64 + k) for k in range(1, top + 1) if k not in have]
            if miss:
                add("⚠", ds[0], f"版本不连续：{' → '.join(vers)}，缺 {'、'.join(miss)}",
                    "版本按 A、B、C 顺序升，不能跳版：确认中间那版是不是漏登记了；"
                    "确实跳过版的，把这一版改回上一版的下一个字母")
        elif len(vers) == 1 and vk(vers[0]) > 1:
            prev = chr(64 + vk(vers[0]) - 1)
            add("·", ds[0], f"清单里只有 {vers[0]} 版，没有 {prev} 版",
                "只登记现行版的，在清单说明里注明、旧版另存；旧版还在现场用的，补登记并安排回收")
        # 发布日期早于上一版
        prev = None
        for d in ds:
            if not d["pub"]:
                continue
            if prev is not None and d["pub"] < prev["pub"]:
                add("✘", d, f"{d['ver']} 版发布于 {fmt_d(d['pub'])}，比上一版 {prev['ver']} 版"
                    f"（{fmt_d(prev['pub'])}）还早",
                    "改版日期必须晚于上一版：核对批准日期；日期倒挂的话，先发的到底是哪一版就说不清了")
            prev = d
        # 作废但标有效
        if vers:
            latest = vers[-1]
            for d in ds:
                if d["ver"] and vk(d["ver"]) < vk(latest) and d["status"] == "有效":
                    add("✘", d, f"{d['ver']} 版已被 {latest} 版替代，状态还写「有效」",
                        f"把 {d['ver']} 版改成「作废」并回收：现场还在用的旧版要收回，换发 {latest} 版")
                if d["ver"] and vk(d["ver"]) == vk(latest) and d["status"] == "作废":
                    add("·", d, f"{latest} 版是现行版本，状态却是「作废」",
                        "确认这份文件是不是整体废止了；整体废止的，把同一编号的所有版本都改成作废")
        # 文件名里写了作废
        for d in ds:
            if d["status"] == "有效" and ("作废" in d["fname"] or "废止" in d["fname"]):
                add("✘", d, "文件名里带「作废/废止」，状态却是有效",
                    "作废文件单独存档，不要放在受控文件清单的有效文件里")

    order = {"✘": 0, "⚠": 1, "·": 2}
    prob.sort(key=lambda p: (order[p["lv"]], p["row"]))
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

def ledger_xlsx(out, docs, groups, prob, today, prefixes, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    grey = PatternFill("solid", fgColor="EDEDED")
    wb = Workbook()

    notes = {}
    for p in prob:
        if p["doc"] is not None:
            notes.setdefault(p["doc"]["row"], []).append(p["what"])

    ws = wb.active
    ws.title = "台账"
    ws["A1"] = f"受控文件台账（基准日 {today.isoformat()}）"
    ws["A1"].font = Font(bold=True, size=13)
    n_st = {s: sum(1 for d in docs if d["status"] == s) for s in STATUSES}
    n_lv = {lv: sum(1 for p in prob if p["lv"] == lv) for lv in ("✘", "⚠", "·")}
    lines = [
        f"文件 {len(groups)} 个编号、{len(docs)} 条版本记录：有效 {n_st['有效']}、"
        f"作废 {n_st['作废']}、待发布 {n_st['待发布']}",
        "文件号按层级编：手册 " + prefixes["手册"] + "、程序文件 " + prefixes["程序文件"] +
        "、作业指导书 " + prefixes["作业指导书"] + "、记录表单 " + prefixes["记录表单"] +
        "（文件名里已经带编号的照用）",
        f"问题：✘ {n_lv['✘']} 条、⚠ {n_lv['⚠']} 条、· {n_lv['·']} 条（明细见「问题清单」页）",
    ]
    lines += list(meta)
    for i, t in enumerate(lines, 2):
        ws.cell(i, 1, t)
    hrow = 2 + len(lines) + 1
    head = ["序号", "文件编号", "文件名称", "层级", "所属部门", "版本", "发布日期", "状态",
            "发放范围", "编号来源", "文件名", "提示"]
    for j, h in enumerate(head, 1):
        c = ws.cell(hrow, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.freeze_panes = ws.cell(hrow + 1, 4)
    for j, w in enumerate([5, 10, 26, 11, 14, 6, 11, 8, 24, 8, 34, 40], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    for r, d in enumerate(docs, hrow + 1):
        vals = [r - hrow, d["num"], d["base"], d["layer"] or LAYER_OTHER, d["dept"], d["ver"],
                d["pub"], d["status"], d["scope"],
                "自动编" if d["num_auto"] else "文件名", d["fname"],
                "；".join(notes.get(d["row"], []))]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            if j == 7:
                c.number_format = "yyyy-mm-dd"
            if j in (3, 9, 12):
                c.alignment = Alignment(wrap_text=True, vertical="top")
        if d["status"] == "作废":
            for j in range(1, len(head) + 1):
                ws.cell(r, j).fill = grey
        if d["status"] == "待发布":
            ws.cell(r, 8).fill = yellow
        if notes.get(d["row"]):
            if any(p["lv"] == "✘" and p["doc"] is d for p in prob):
                ws.cell(r, 12).fill = red

    # 二、版本对比
    ws2 = wb.create_sheet("版本对比")
    head = ["文件编号", "文件名称", "层级", "所属部门", "版本数", "版本沿革", "是否连续",
            "当前版本", "当前状态", "当前发布日期", "发放范围", "提示"]
    for j, h in enumerate(head, 1):
        c = ws2.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    ws2.freeze_panes = "C2"
    for j, w in enumerate([10, 26, 11, 14, 7, 46, 22, 9, 9, 13, 24, 30], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    for r, (num, ds) in enumerate(sorted(groups.items()), 2):
        vers = sorted({d["ver"] for d in ds if d["ver"]}, key=vk)
        chain = " → ".join(f"{d['ver'] or '?'}（{fmt_d(d['pub']) or '—'}，{d['status'] or '?'}）" for d in ds)
        miss, cont = [], "只有一个版本"
        if len(vers) >= 2:
            have = {vk(v) for v in vers}
            miss = [chr(64 + k) for k in range(1, vk(vers[-1]) + 1) if k not in have]
            cont = "连续" if not miss else f"不连续：缺 {'、'.join(miss)}"
        cur = ds[-1]
        vals = [num, cur["base"], cur["layer"] or LAYER_OTHER, cur["dept"], len(vers), chain, cont,
                cur["ver"], cur["status"], cur["pub"], cur["scope"],
                "；".join(t for d in ds for t in notes.get(d["row"], []))]
        for j, v in enumerate(vals, 1):
            c = ws2.cell(r, j, v)
            if j == 10:
                c.number_format = "yyyy-mm-dd"
            if j in (2, 6, 12):
                c.alignment = Alignment(wrap_text=True, vertical="top")
        if miss:
            ws2.cell(r, 7).fill = yellow

    # 三、问题清单
    ws3 = wb.create_sheet("问题清单")
    head = ["级别", "文件编号", "文件名", "版本", "问题", "怎么改"]
    for j, h in enumerate(head, 1):
        c = ws3.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    ws3.freeze_panes = "C2"
    for j, w in enumerate([6, 10, 38, 7, 56, 56], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w
    for r, p in enumerate(prob, 2):
        d = p["doc"] or {}
        vals = [p["lv"], d.get("num", ""), d.get("fname", ""), d.get("ver", ""), p["what"], p["fix"]]
        for j, v in enumerate(vals, 1):
            c = ws3.cell(r, j, v)
            if j >= 5:
                c.alignment = Alignment(wrap_text=True, vertical="top")
            if j == 1:
                c.alignment = Alignment(horizontal="center")
        if p["lv"] == "✘":
            ws3.cell(r, 1).fill = red
        elif p["lv"] == "⚠":
            ws3.cell(r, 1).fill = yellow
    if not prob:
        ws3.cell(2, 1, "·")
        ws3.cell(2, 5, "没查出问题")

    # 四、发放签收表
    ws4 = wb.create_sheet("发放签收表")
    ws4["A1"] = "受控文件发放签收表（只列有效和待发布的现行版本；发放范围写在后面，签收时一行一份）"
    ws4["A1"].font = Font(bold=True, size=12)
    head = ["序号", "文件编号", "文件名称", "版本", "发布日期", "发放范围", "发放份数",
            "领取人签字", "签收日期", "备注"]
    for j, h in enumerate(head, 1):
        c = ws4.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    ws4.freeze_panes = "C3"
    for j, w in enumerate([5, 10, 30, 6, 11, 26, 8, 12, 12, 18], 1):
        ws4.column_dimensions[get_column_letter(j)].width = w
    live = [d for d in docs if d["status"] in ("有效", "待发布")]
    live.sort(key=lambda d: (LAYERS.index(d["layer"]) if d["layer"] in LAYERS else 9, d["num"], vk(d["ver"])))
    for r, d in enumerate(live, 3):
        vals = [r - 2, d["num"], d["base"], d["ver"], d["pub"], d["scope"], None, None, None,
                "待发布" if d["status"] == "待发布" else ""]
        for j, v in enumerate(vals, 1):
            c = ws4.cell(r, j, v)
            if j == 5:
                c.number_format = "yyyy-mm-dd"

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

    def save(self, out):
        self.d.save(str(out))


def list_docx(out, docs, groups, prob, today, prefixes, src):
    d = Doc()
    d.p("受控文件清单", 18, "黑体", True, center=True, after=2)
    n_st = {s: sum(1 for x in docs if x["status"] == s) for s in STATUSES}
    d.p(f"基准日 {today.isoformat()}　｜　文件 {len(groups)} 个编号、{len(docs)} 条版本记录"
        f"（有效 {n_st['有效']}、待发布 {n_st['待发布']}、作废 {n_st['作废']}）", 9,
        color=(110, 110, 110), center=True, after=2)
    d.p(f"来源：{src}　｜　编制：____________　审核：____________　批准：____________",
        9, color=(110, 110, 110), center=True, after=10)

    head = ["序号", "文件编号", "文件名称", "版本", "发布日期", "状态", "发放范围"]
    widths = [0.9, 2.1, 5.8, 1.2, 2.2, 1.6, 3.6]
    idx = 0
    for layer in LAYERS:
        ds = [x for x in docs if x["layer"] == layer and x["status"] in ("有效", "待发布")]
        ds.sort(key=lambda x: (x["num"], vk(x["ver"])))
        d.h(f"{LAYERS.index(layer) + 1}、{layer}（{len(ds)} 份）· 前缀 {prefixes[layer]}")
        if not ds:
            d.p("（这一层没有有效文件）", 10, color=(110, 110, 110))
            continue
        rows = []
        for x in ds:
            idx += 1
            rows.append([idx, x["num"], x["base"], x["ver"], fmt_d(x["pub"]) or "—",
                         x["status"], x["scope"] or "（没填）"])
        d.table(head, rows, widths, 9)

    d.h("附、作废文件（回收清单）")
    dead = [x for x in docs if x["status"] == "作废"]
    dead.sort(key=lambda x: (x["num"], vk(x["ver"])))
    if dead:
        d.table(["文件编号", "文件名称", "版本", "发布日期", "发放范围", "回收情况"],
                [[x["num"], x["base"], x["ver"], fmt_d(x["pub"]) or "—", x["scope"] or "—", ""]
                 for x in dead], [2.2, 6.2, 1.4, 2.4, 3.4, 1.8], 9)
        d.hint("作废文件由文控回收并加盖「作废」章；确需留存的，单独登记用途和保管人。")
    else:
        d.p("没有作废文件。")

    d.p(after=6)
    d.table(None, [["编制人 / 日期：", "审核人 / 日期：", "批准人 / 日期："]], [5.8, 5.8, 5.8], 10)
    bad = [p for p in prob if p["lv"] == "✘"]
    if bad:
        d.hint(f"注意：这份清单还有 {len(bad)} 条必须改的问题（编号重复、版本跳版、作废仍标有效等），"
               "明细见受控文件台账.xlsx 的「问题清单」页。")
    d.save(out)


def changes_md(out, docs, groups, prob, today, prefixes, src):
    n_st = {s: sum(1 for x in docs if x["status"] == s) for s in STATUSES}
    multi = {num: ds for num, ds in groups.items() if len(ds) > 1}
    L = []
    L.append("# 体系文件版本变更说明")
    L.append("")
    L.append(f"- 基准日：{today.isoformat()}")
    L.append(f"- 来源：{src}")
    L.append(f"- 规模：{len(groups)} 个文件编号、{len(docs)} 条版本记录"
             f"（有效 {n_st['有效']}、待发布 {n_st['待发布']}、作废 {n_st['作废']}）")
    L.append("- 文件号规则：" + "、".join(f"{k} {v}" for k, v in prefixes.items() if k != LAYER_OTHER))
    L.append("")
    L.append("## 一、汇总")
    L.append("")
    L.append(f"- 有历史版本的文件 {len(multi)} 份（同编号多条记录）")
    L.append(f"- 待发布 {n_st['待发布']} 份，作废在册 {n_st['作废']} 份")
    L.append(f"- 数据问题 {len(prob)} 条（✘ {sum(1 for p in prob if p['lv'] == '✘')}、"
             f"⚠ {sum(1 for p in prob if p['lv'] == '⚠')}、· {sum(1 for p in prob if p['lv'] == '·')}）")
    L.append("")
    L.append("## 二、逐份说明")
    L.append("")
    for layer in LAYERS:
        ds = [x for x in docs if x["layer"] == layer]
        if not ds:
            continue
        L.append(f"### {layer}")
        L.append("")
        for num in sorted({x["num"] for x in ds}, key=lambda n: n):
            for base in dict.fromkeys(x["base"] for x in groups[num]):
                g = [x for x in groups[num] if x["base"] == base]
                cur = g[-1]
                L.append(f"#### {num} {cur['base']}（{cur['dept'] or '部门没填'}）")
                L.append("")
                chain = " → ".join(f"{x['ver'] or '?'} 版（{fmt_d(x['pub']) or '日期没填'}，"
                                   f"{x['status'] or '状态没填'}）" for x in g)
                L.append(f"- 版本沿革：{chain}")
                L.append(f"- 当前版本：{cur['ver'] or '没填'}，{cur['status'] or '没填'}，"
                         f"发布 {fmt_d(cur['pub']) or '没填'}")
                L.append(f"- 发放范围：{cur['scope'] or '（没填）'}")
                if len(g) > 1:
                    prev = g[-2]
                    bits = []
                    if prev["ver"] != cur["ver"]:
                        bits.append(f"版本 {prev['ver']} → {cur['ver']}")
                    if prev["pub"] and cur["pub"]:
                        bits.append(f"发布日期 {fmt_d(prev['pub'])} → {fmt_d(cur['pub'])}")
                    if prev["scope"] != cur["scope"]:
                        bits.append(f"发放范围 {prev['scope'] or '空'} → {cur['scope'] or '空'}")
                    L.append("- 本次变化：" + ("；".join(bits) if bits else "只登记了新版本，字段内容没变"))
                else:
                    L.append("- 本次变化：清单里只有这一版，按新发布处理（要写清修订内容，"
                             "脚本只能看出登记了什么）")
                mine = [p for p in prob if p["doc"] and p["doc"]["num"] == num
                        and p["doc"]["base"] == base and p["lv"] == "✘"]
                if mine:
                    L.append("- 待处理：" + "；".join(p["what"] for p in mine))
                L.append("")
    L.append("## 三、作废与回收")
    L.append("")
    dead = sorted([x for x in docs if x["status"] == "作废"], key=lambda x: (x["num"], vk(x["ver"])))
    if dead:
        for x in dead:
            L.append(f"- {x['num']} {x['base']} {x['ver']} 版（发布 {fmt_d(x['pub']) or '—'}，"
                     f"原发放范围：{x['scope'] or '—'}）：回收旧版、加盖作废章、更新发放记录")
    else:
        L.append("- 没有作废文件。")
    L.append("")
    L.append("## 四、待发布")
    L.append("")
    pend = [x for x in docs if x["status"] == "待发布"]
    if pend:
        for x in pend:
            L.append(f"- {x['num']} {x['base']} {x['ver']} 版，计划发布 {fmt_d(x['pub']) or '未定'}；"
                     f"发布前完成审批和发放签收")
    else:
        L.append("- 没有待发布文件。")
    L.append("")
    L.append("## 五、口径")
    L.append("")
    L.append("- 文件号：文件名里带「XX-01」的照用，没带的按层级顺序自动编；"
             "同一编号的版本按 A、B、C 排序，数字版本按 1=A、2=B 折算。")
    L.append("- 版本不连续、发布日期早于上一版、作废文件仍标有效，都是按同一编号的版本记录比出来的；"
             "清单里只登记现行版的，这几项查不出来。")
    L.append("- 变更内容（改了哪一章、哪一条）脚本看不出来，这里只写登记层面的变化；"
             "修订说明要由编制人补。")
    L.append("- 发放回收以实际签收记录为准；这份说明不替代文控的发放回收台账。")
    out.write_text("\n".join(L) + "\n", encoding="utf-8")


# ---------- 命令 ----------

def parse_prefix(s, base=DEFAULT_PREFIX):
    if not s:
        return dict(base)
    parts = [p.strip().upper() for p in str(s).split(",")]
    if len(parts) != 4:
        raise hk.UserError("--prefix 要写四个前缀，按 手册,程序文件,作业指导书,记录表单 的顺序，例如 QM,PD,WI,RF")
    for p in parts:
        if not re.fullmatch(r"[A-Z]{1,4}", p):
            raise hk.UserError(f"前缀「{p}」不合规：只能写 1–4 个英文字母，例如 QM")
    d = dict(zip(LAYERS, parts))
    d[LAYER_OTHER] = "QT"
    return d


def load_one(path, sheet=None, prefix=None, today_raw=None):
    f = hk.need_file(path, ".xlsx", ".xlsm", ".csv", ".xls")
    rows, sheet, hrow, cols = load_table(f, sheet)
    if "fname" not in cols:
        raise hk.UserError("没认出「文件名」列：表头写上 文件名 / 文件名称，放在前几行，别合并单元格")
    docs = parse_docs(rows, hrow, cols)
    if not docs:
        raise hk.UserError("表头认出来了，但一份文件也没读到：检查是不是从表头下面就开始空着")
    prefixes = parse_prefix(prefix)
    assign_numbers(docs, prefixes)
    groups = group(docs)
    today = date.today()
    if today_raw:
        d0 = parse_date(today_raw)
        if d0 is None:
            raise hk.UserError("--today 要写成 2026-06-30 这样")
        today = d0
    prob = problems(docs, groups, prefixes, today)
    docs.sort(key=lambda d: (LAYERS.index(d["layer"]) if d["layer"] in LAYERS else 9,
                             d["num"], vk(d["ver"])))
    return {"f": f, "sheet": sheet, "cols": cols, "docs": docs, "groups": groups,
            "prob": prob, "prefixes": prefixes, "today": today}


def cmd_ledger(a):
    L = load_one(a.file, a.sheet, a.prefix, a.today)
    docs, groups, prob, prefixes, today = L["docs"], L["groups"], L["prob"], L["prefixes"], L["today"]
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(out_dir / "受控文件台账.xlsx")
    doc = hk.new_path(out_dir / "文件清单.docx")
    md = hk.new_path(out_dir / "版本变更说明.md")

    src = f"{L['f'].name} · {L['sheet']}"
    meta = [f"数据来源：{L['f'].name}（工作表「{L['sheet']}」）"]
    ledger_xlsx(xls, docs, groups, prob, today, prefixes, meta)
    list_docx(doc, docs, groups, prob, today, prefixes, src)
    changes_md(md, docs, groups, prob, today, prefixes, src)

    n_st = {s: sum(1 for d in docs if d["status"] == s) for s in STATUSES}
    bad = [p for p in prob if p["lv"] == "✘"]
    warn = [p for p in prob if p["lv"] == "⚠"]

    print(f"读表：{L['f'].name}（工作表「{L['sheet']}」）　{len(docs)} 条记录、{len(groups)} 个编号")
    print("认出列：" + "、".join(ROLE_NAME[r] for r in ORDER if r in L["cols"]))
    print(f"基准日 {today.isoformat()}　文件号："
          + "　".join(f"{k} {v}" for k, v in prefixes.items() if k != LAYER_OTHER))
    print(f"状态：有效 {n_st['有效']}、作废 {n_st['作废']}、待发布 {n_st['待发布']}"
          f"；层级：" + "、".join(f"{x} {sum(1 for d in docs if d['layer'] == x)}" for x in LAYERS))

    print("\n一、按层级")
    print_table(["层级", "编号数", "有效", "作废", "待发布"],
                [[x, len({d['num'] for d in docs if d['layer'] == x}),
                  sum(1 for d in docs if d['layer'] == x and d['status'] == '有效'),
                  sum(1 for d in docs if d['layer'] == x and d['status'] == '作废'),
                  sum(1 for d in docs if d['layer'] == x and d['status'] == '待发布')] for x in LAYERS])

    print("\n二、有历史版本的文件")
    multi = [(n, ds) for n, ds in sorted(groups.items()) if len(ds) > 1]
    if multi:
        print_table(["编号", "名称", "版本沿革"],
                    [[n, ds[-1]["base"],
                      " → ".join(f"{d['ver'] or '?'}({fmt_d(d['pub']) or '—'},{d['status'][:2]})"
                                 for d in ds)] for n, ds in multi])
    else:
        print("  没有：清单里每个编号只有一版。")

    print(f"\n三、问题：✘ {len(bad)}、⚠ {len(warn)}、· {sum(1 for p in prob if p['lv'] == '·')}")
    for p in prob[:8]:
        print(f"  {p['lv']} {p['what']}")

    print("\n已生成：")
    print(f"  {xls}")
    print("    4 张表：台账（一条版本一行）、版本对比（一个编号一行，版本沿革、是否连续）、"
          "问题清单、发放签收表")
    print(f"  {doc}")
    print("    文件清单：按四层分节列有效和待发布文件，附件是作废文件回收清单，末尾签字栏")
    print(f"  {md}")
    print("    版本变更说明：汇总、逐份版本沿革和本次变化、作废回收、待发布、口径")
    if bad:
        print(f"\n有 {len(bad)} 条必须改的问题：先跑 check 看怎么改，改完重新跑 ledger。")
    return 0


def cmd_check(a):
    L = load_one(a.file, a.sheet, a.prefix, a.today)
    prob, docs, groups = L["prob"], L["docs"], L["groups"]
    bad = [p for p in prob if p["lv"] == "✘"]
    warn = [p for p in prob if p["lv"] == "⚠"]
    info = [p for p in prob if p["lv"] == "·"]

    print(f"体系文件检查：{L['f'].name}（工作表「{L['sheet']}」）　{len(docs)} 条记录、"
          f"{len(groups)} 个编号　基准日 {L['today'].isoformat()}")
    print("认出列：" + "、".join(ROLE_NAME[r] for r in ORDER if r in L["cols"]))
    for role, label in (("layer", "层级"), ("pub", "发布日期"), ("scope", "发放范围"), ("status", "状态")):
        if role not in L["cols"]:
            print(f"  ✘ 缺列：{label}")
    print()

    def dump(rows, tag, head):
        if not rows:
            print(f"{tag} {head}（0）")
            return
        print(f"{tag} {head}（{len(rows)}）")
        for i, p in enumerate(rows, 1):
            d = p["doc"] or {}
            where = f"{d.get('fname', '')}" + (f"（第 {p['row']} 行）" if p["row"] else "")
            print(f"  {i}. {where}　{p['what']}")
            print(f"     怎么改：{p['fix']}")

    dump(bad, "✘", "必须改：编号、版本、日期、状态错了，台账和发放记录都不可信")
    print()
    dump(warn, "⚠", "留意：能出表，但要补齐")
    print()
    dump(info, "·", "看情况：提醒一下，不算错")

    print(f"\n合计：{len(docs)} 条记录；✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
    if bad:
        print("先把 ✘ 改掉，再跑 ledger；不然版本沿革和发放签收表都是错的。")
    else:
        print("✘ 没有；可以跑 ledger 出受控文件台账、文件清单和版本变更说明。")
    return 0


def cur_by_base(groups):
    """每个文件（按名称）取现行版本：同一编号下有多个名称的，各算各的"""
    m = {}
    for ds in groups.values():
        for base in {d["base"] for d in ds}:
            m[base] = max([d for d in ds if d["base"] == base],
                          key=lambda d: (vk(d["ver"]), d["row"]))
    return m


def cmd_compare(a):
    old = load_one(a.old, a.sheet_old, a.prefix, None)
    new = load_one(a.new, a.sheet_new, a.prefix, None)
    o, n = old["groups"], new["groups"]
    ob, nb = cur_by_base(o), cur_by_base(n)

    common = set(ob) & set(nb)
    renum, rev, same = [], [], []
    for base in sorted(common):
        a1, b1 = ob[base], nb[base]
        if a1["num"] != b1["num"]:
            renum.append((a1, b1))
        elif a1["ver"] != b1["ver"] or a1["status"] != b1["status"] or a1["pub"] != b1["pub"]:
            rev.append((a1["num"], a1, b1))
        else:
            same.append((a1["num"], a1, b1))
    renum.sort(key=lambda x: x[1]["num"])
    rev.sort(key=lambda x: x[0])
    same.sort(key=lambda x: x[0])

    # 名称变了但编号没变：同一编号下把对不上的旧名和新名按相似度配起来
    left_old = {b: d for b, d in ob.items() if b not in common}
    left_new = {b: d for b, d in nb.items() if b not in common}
    renamed = []
    import difflib
    for base in sorted(left_old):
        ov = left_old[base]
        cands = [d for d in left_new.values() if d["num"] == ov["num"]]
        if not cands:
            continue
        pick = max(cands, key=lambda d: difflib.SequenceMatcher(None, base, d["base"]).ratio())
        renamed.append((ov["num"], ov, pick))
        left_new.pop(pick["base"], None)
    renamed.sort(key=lambda x: x[0])
    added = sorted([d for d in left_new.values()], key=lambda d: d["num"])
    removed = sorted([d for d in left_old.values() if d["base"] not in {x[1]["base"] for x in renamed}],
                     key=lambda d: d["num"])
    renum_keys = {x[1]["num"] for x in renum}

    print(f"对比：上版 {old['f'].name}（{len(o)} 个编号）→ 新版 {new['f'].name}（{len(n)} 个编号）")
    print(f"基准日 {new['today'].isoformat()}　文件号："
          + "　".join(f"{k} {v}" for k, v in new["prefixes"].items() if k != LAYER_OTHER))
    print()

    def block(title, rows, head, fmt):
        print(f"{title}（{len(rows)}）")
        if not rows:
            print("  没有。\n")
            return
        print_table(head, [fmt(x) for x in rows])
        print()

    block("一、新增", added, ["编号", "名称", "版本", "状态"],
          lambda d: [d["num"], d["base"], d["ver"], d["status"]])
    block("二、删除", removed, ["编号", "名称", "版本", "状态"],
          lambda d: [d["num"], d["base"], d["ver"], d["status"]])
    block("三、改版", rev, ["编号", "名称", "原版本", "新版本", "原发布", "新发布"],
          lambda x: [x[0], x[2]["base"], x[1]["ver"], x[2]["ver"],
                     fmt_d(x[1]["pub"]), fmt_d(x[2]["pub"])])
    block("四、改名", renamed, ["编号", "原名称", "新名称", "版本"],
          lambda x: [x[0], x[1]["base"], x[2]["base"], x[2]["ver"]])
    block("五、重编号", renum, ["原编号", "新编号", "名称", "版本"],
          lambda x: [x[0]["num"], x[1]["num"], x[1]["base"], x[1]["ver"]])
    print(f"六、没变（{len(same)}）")

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    md = hk.new_path(out_dir / "版本变更对比.md")
    L = ["# 体系文件版本变更对比", "",
         f"- 上版清单：{old['f'].name}（{len(o)} 个编号）",
         f"- 新版清单：{new['f'].name}（{len(n)} 个编号）",
         f"- 基准日：{new['today'].isoformat()}", "",
         "## 汇总", "",
         f"- 新增 {len(added)}、删除 {len(removed)}、改版 {len(rev)}、改名 {len(renamed)}、"
         f"重编号 {len(renum)}、没变 {len(same)}", ""]

    def md_block(title, rows, fmt):
        L.append(f"## {title}（{len(rows)}）")
        L.append("")
        if not rows:
            L.append("- 没有。")
            L.append("")
            return
        for x in rows:
            L.append("- " + fmt(x))
        L.append("")

    md_block("新增", added, lambda d: f"{d['num']} {d['base']}（{d['ver']} 版，{d['status']}）")
    md_block("删除", removed, lambda d: f"{d['num']} {d['base']}（{d['ver']} 版，{d['status']}）")
    md_block("改版", rev, lambda x: f"{x[0]} {x[2]['base']}：{x[1]['ver']} 版"
                                   f"（{fmt_d(x[1]['pub']) or '—'}）→ {x[2]['ver']} 版"
                                   f"（{fmt_d(x[2]['pub']) or '—'}）")
    md_block("改名", renamed, lambda x: f"{x[0]}：{x[1]['base']} → {x[2]['base']}")
    md_block("重编号", renum, lambda x: f"{x[1]['base']}：{x[0]['num']} → {x[1]['num']}")
    L += ["## 口径", "",
          "- 文件按名称认同一份：同一编号下名称变了算改名，名称没变、版本变了算改版，"
          "名称和版本都没变、只是编号变了算重编号。",
          "- 编号取自文件名开头的「XX-01」；文件名里没编号的会在各自清单里自动编，"
          "新旧清单可能对不上，这种文件建议把编号写进文件名。",
          "- 只比每份文件的现行版本（同一名称的最高版本）；中间版本的差异看受控文件台账的版本对比页。",
          "- 变更内容（改了哪一章）看不出来，要编制人补修订说明。"]
    md.write_text("\n".join(L) + "\n", encoding="utf-8")

    print(f"\n已生成：{md}")
    if renum_keys:
        print("提示：有文件只是编号变了，文件名没变——确认是有意重编号，还是文件名里没写编号。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out_dir = Path(a.out).expanduser() if a.out else Path.cwd()
    if out_dir.suffix.lower() == ".xlsx":
        out_dir = out_dir.parent

    new_rows = [
        ["QM-01 质量手册_A.docx", "手册", "综合管理部", "A", "2023-06-01", "全公司", "作废"],
        ["QM-01 质量手册_B.docx", "手册", "综合管理部", "B", "2025-07-01", "全公司", "有效"],
        ["QM-02 环境职业健康安全手册_A.docx", "手册", "安全环保部", "A",
         (date.today() + timedelta(days=15)).isoformat(), "全公司", "待发布"],
        ["PD-01 文件控制程序_A.docx", "程序文件", "综合管理部", "A", "2023-05-01", "全公司", "作废"],
        ["PD-01 文件控制程序_B.docx", "程序文件", "综合管理部", "B", "2025-03-01", "全公司", "有效"],
        ["PD-02 记录控制程序_A.docx", "程序文件", "综合管理部", "A", "2024-01-01", "全公司", "有效"],
        ["PD-02 记录控制程序_A.docx", "程序文件", "综合管理部", "A", "2024-01-01", "全公司", "有效"],
        ["PD-03 内部审核程序_A.docx", "程序文件", "品质部", "A", "2024-10-01", "品质部、各部门", "作废"],
        ["PD-03 内部审核程序_C.docx", "程序文件", "品质部", "C", "2025-02-01", "品质部、各部门", "有效"],
        ["PD-04 不合格品控制程序_A.docx", "程序文件", "品质部", "A", "2025-05-01", "品质部、生产部", "作废"],
        ["PD-04 不合格品控制程序_B.docx", "程序文件", "品质部", "B", "2025-03-01", "品质部、生产部", "有效"],
        ["PD-06 采购控制程序_A.docx", "程序文件", "采购部", "A", "2024-04-01", "采购部、仓储部", "有效"],
        ["PD-06 供应商管理程序_A.docx", "程序文件", "采购部", "A", "2024-04-01", "采购部、仓储部", "有效"],
        ["PD-07 管理评审程序_A.docx", "程序文件", "综合管理部", "A", "2023-11-01", "全公司", "有效"],
        ["PD-07 管理评审程序_B.docx", "程序文件", "综合管理部", "B", "2025-01-01", "全公司", "有效"],
        ["WI-01 数控车床操作规程_A.docx", "作业指导书", "生产部", "A", "2024-02-01", "生产部", "作废"],
        ["WI-01 数控车床操作规程_B.docx", "作业指导书", "生产部", "B", "2025-04-01", "生产部", "有效"],
        ["WI-02 装配作业指导书_A.docx", "作业指导书", "生产部", "A", "2024-08-01", "生产部", "有效"],
        ["WI-03 叉车安全操作规程_B.docx", "作业指导书", "仓储部", "B", "2025-06-01", "仓储部", "有效"],
        ["装配检验作业指导书_A.docx", "作业指导书", "品质部", "A", "2024-09-01", "品质部", "有效"],
        ["WI-05 焊接作业指导书.docx", "作业指导书", "生产部", "B", "2025-03-01", "生产部", "有效"],
        ["WI-06 危险化学品使用规程_B.docx", "作业指导书", "仓储部", "B", "2025-02-01", "仓储部、生产部", "有效"],
        ["RF-01 设备点检表_B.xlsx", "记录表单", "生产部", "B", "2025-05-01", "生产部", "有效"],
        ["RF-02 培训签到表_A.docx", "记录表单", "综合管理部", "A", "2024-03-01", "", "有效"],
        ["RF-03 隐患整改台账_A.xlsx", "记录表单", "安全环保部", "A", "2025-08-01", "安全环保部、生产部", "有效"],
    ]

    old_rows = []
    for r in new_rows:
        name = r[0]
        if name.startswith(("WI-06", "PD-06 供应商", "PD-03")):
            continue
        row = list(r)
        if row[0].startswith("PD-06 采购控制程序"):
            row[0] = "PD-06 采购程序_A.docx"
        if row[0].startswith("WI-05"):
            row[0], row[3], row[4] = "WI-05 焊接作业指导书_A.docx", "A", "2024-07-01"
        old_rows.append(row)
    old_rows.insert(6, ["PD-03 内部审核程序_A.docx", "程序文件", "品质部", "A", "2024-10-01",
                        "品质部、各部门", "有效"])
    old_rows.append(["PD-08 持续改进程序_A.docx", "程序文件", "综合管理部", "A", "2024-05-01",
                     "全公司", "有效"])

    def write(path, rows, title):
        wb = Workbook()
        ws = wb.active
        ws.title = "文件清单"
        ws["A1"] = f"示例{title}（文件名、部门、日期都是编的，只用来试 check / ledger / compare）"
        ws["A1"].font = Font(bold=True, size=12)
        head = ["文件名", "层级", "所属部门", "现行版本", "发布日期", "发放范围", "状态"]
        for j, h in enumerate(head, 1):
            c = ws.cell(2, j, h)
            c.font = Font(bold=True)
            c.fill = PatternFill("solid", fgColor="DCE6F1")
            c.alignment = Alignment(horizontal="center")
        for i, row in enumerate(rows, 3):
            for j, v in enumerate(row, 1):
                c = ws.cell(i, j, v)
                if j == 5:
                    c.number_format = "yyyy-mm-dd"
        for j, w in enumerate([36, 12, 14, 9, 12, 24, 9], 1):
            ws.column_dimensions[get_column_letter(j)].width = w
        ws.freeze_panes = "A3"
        wb.save(str(path))

    p1 = hk.new_path(out_dir / "文件清单.xlsx")
    write(p1, new_rows, "体系文件清单")
    p2 = hk.new_path(out_dir / "文件清单-上版.xlsx")
    write(p2, old_rows, "体系文件清单（上版，用来试 compare）")

    print(f"已存：{p1}")
    print(f"已存：{p2}")
    print(f"\n新版 {len(new_rows)} 条记录，覆盖手册/程序文件/作业指导书/记录表单四层；"
          "文件名里带编号的照用，装配检验作业指导书没有编号，会自动编成 WI-04。")
    print("故意留了 6 处问题，用来试 check 能不能找出来：")
    print("  1. PD-02 记录控制程序_A 写了两行：编号和版本都重复")
    print("  2. PD-03 内部审核程序是 A 版和 C 版：缺 B，版本不连续")
    print("  3. PD-04 B 版发布在 2025-03-01，比 A 版的 2025-05-01 还早：发布日期倒挂")
    print("  4. PD-07 A 版已被 B 版替代，状态还写「有效」：作废文件仍在有效")
    print("  5. PD-06 同一个编号用在「采购控制程序」和「供应商管理程序」两个文件上")
    print("  6. WI-05 焊接作业指导书 文件名里没有版本标记；RF-02 培训签到表 发放范围空着")
    print("\n上版清单比新版少了 WI-06（新增）、多了 PD-08（删除），"
          "PD-03 是 A 版（改版）、PD-06 叫「采购程序」（改名）；"
          "新版 PD-06 下另有一份「供应商管理程序」，对比时会算成新增。")
    print("接着跑：check 文件清单.xlsx　ledger 文件清单.xlsx　"
          "compare 文件清单-上版.xlsx 文件清单.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读文件清单、能写受控文件台账 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '?')}：能写文件清单 Word")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    print("版本变更说明和对比用 Markdown，只用标准库，不需要额外装包。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="iso.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("ledger", help="出受控文件台账 Excel、文件清单 Word、版本变更说明 Markdown")
    c.add_argument("file")
    c.add_argument("--sheet", help="Excel 里第几张表")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c.add_argument("--prefix", default="QM,PD,WI,RF",
                   help="四个层级的前缀：手册,程序文件,作业指导书,记录表单（默认 QM,PD,WI,RF）")
    c.add_argument("--today", help="按哪天算（默认今天）")

    c = s.add_parser("check", help="查编号、版本、日期、发放范围、状态、文件名")
    c.add_argument("file")
    c.add_argument("--sheet")
    c.add_argument("--prefix", default="QM,PD,WI,RF")
    c.add_argument("--today")

    c = s.add_parser("compare", help="对比新旧两版清单：新增、删除、改版、改名、重编号")
    c.add_argument("old", help="上版清单")
    c.add_argument("new", help="新版清单")
    c.add_argument("--sheet-old")
    c.add_argument("--sheet-new")
    c.add_argument("--out-dir")
    c.add_argument("--prefix", default="QM,PD,WI,RF")

    c = s.add_parser("sample", help="造新版和上版两份示例清单，里面留了 6 处问题")
    c.add_argument("--out", help="存到哪个目录")

    return hk.run(p, {"ledger": cmd_ledger, "check": cmd_check,
                      "compare": cmd_compare, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
