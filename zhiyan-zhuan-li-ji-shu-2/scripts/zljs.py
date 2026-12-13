"""专利技术路线对比：读技术路线表（路线、专利号、申请人、年份、关键技术特征、
解决的问题、技术效果、证据来源），按路线汇总专利数、年份跨度、申请人数，
把每条路线的特征并成一个集合，两两算 Jaccard 重合度，超过阈值标同质化；
查专利号重复、年份越界（早于 1985 或晚于今年）、特征为空、技术效果为空、
效果没有证据来源、路线只有 1 件。
出路线对比表、特征矩阵、汇总三份 Excel。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
import unicodedata
from datetime import date, datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("技术路线对比只按表里的记录算：重合度是关键技术特征的字面重合（分号分隔、去空格、不分大小写），"
            "不是技术实质相同；专利号、申请人、年份以专利检索结果为准，表里写错的会直接算错。")

SAME_SIM = Decimal("0.60")     # 重合度超过多少算同质化
MIN_YEAR = 1985                # 中国专利法 1985 年施行，比这早的年份多半看错

# ---------- 表头 ----------

PAT_ALIASES = {
    "route": ("路线", "技术路线", "技术分支", "技术流派", "技术方向", "方向", "路线名称",
              "技术路线名称", "分支", "技术路线分类"),
    "patent": ("专利号", "专利", "公开号", "申请号", "授权号", "专利编号", "专利号码",
               "专利公开号", "公告号", "公开号/申请号"),
    "applicant": ("申请人", "专利权人", "申请单位", "权利人", "申请人名称", "申请机构",
                  "单位", "机构"),
    "year": ("年份", "申请年", "申请年份", "公开年", "公开年份", "年度", "年", "申请年度"),
    "feat": ("关键技术特征", "技术特征", "关键特征", "特征", "技术要点", "关键技术",
             "核心特征", "核心技术特征", "关键技术点"),
    "problem": ("解决的问题", "问题", "技术问题", "要解决的问题", "痛点", "解决的技术问题",
                "针对的问题"),
    "effect": ("技术效果", "效果", "有益效果", "技术优势", "效果说明", "技术效果说明", "成效"),
    "evidence": ("证据来源", "来源", "证据", "出处", "来源文献", "文献来源", "证据出处", "依据"),
}
PAT_ORDER = ["route", "patent", "applicant", "year", "feat", "problem", "effect", "evidence"]
PAT_NAME = {"route": "路线", "patent": "专利号", "applicant": "申请人", "year": "年份",
            "feat": "关键技术特征", "problem": "解决的问题", "effect": "技术效果",
            "evidence": "证据来源"}

LV_ORDER = {"✘": 0, "⚠": 1, "·": 2}
CAT_LABEL = {
    "zero-row": "空行",
    "other": "别的",
    "dup": "专利号重复",
    "year": "年份越界",
    "feature": "特征为空",
    "evidence": "效果无证据",
    "effect": "技术效果为空",
    "single": "单件路线",
    "sim": "同质化",
    "route": "路线为空",
}
CHECK_CATS = ["dup", "year", "feature", "evidence", "effect", "sim", "single", "other", "route"]

FEAT_SPLIT = re.compile(r"[;；\n\r]+")
YEAR_RE = re.compile(r"(?<!\d)(1[89]\d{2}|20\d{2})(?!\d)")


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


def score_pat(cols):
    if "route" not in cols or "patent" not in cols:
        return -1
    return len(cols) + (2 if "feat" in cols else 0) + (2 if "year" in cols else 0)


def find_pat_header(rows):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, PAT_ALIASES, PAT_ORDER)
        sc = score_pat(cols)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2], best[0]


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


# ---------- 单元格、年份、特征 ----------

def sval(v):
    """单元格转文字：数字型的专利号别变成 2.019e+09，日期转成 2020-01-01"""
    if v is None:
        return ""
    if isinstance(v, bool):
        return "是" if v else "否"
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    if isinstance(v, datetime):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, date):
        return v.isoformat()
    return str(v).replace("　", " ").strip()


def parse_year(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, datetime):
        return v.year
    if isinstance(v, date):
        return v.year
    if isinstance(v, (int, float)):
        x = int(v)
        return x if 1900 <= x <= 2200 else None
    m = YEAR_RE.search(str(v))
    return int(m.group(1)) if m else None


def split_feats(text):
    """关键技术特征按分号分开，去空格、不分大小写；返回 (规范化集合, 显示名映射)"""
    feats, names = [], {}
    for x in FEAT_SPLIT.split(str(text or "")):
        raw = re.sub(r"[\s　]+", "", x).strip()
        if not raw:
            continue
        key = raw.lower()
        if key not in names:
            names[key] = raw
            feats.append(key)
    return set(feats), names


def norm_patent(s):
    return re.sub(r"[\s\-－—–_/、]", "", str(s or "")).upper()


def short(s, n=16):
    s = str(s or "")
    return s if len(s) <= n else s[:n] + "…"


def q1(x):
    return Decimal(x).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP)


def q3(x):
    return Decimal(x).quantize(Decimal("0.001"), rounding=ROUND_HALF_UP)


def pct(x):
    return f"{float(x) * 100:.1f}%"


# ---------- 解析 ----------

def parse_rows(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        r = rows[i]
        if all(sval(c) == "" for c in r):
            continue

        def g(role):
            j = cols.get(role)
            return r[j] if (j is not None and j < len(r)) else None

        route = re.sub(r"\s+", " ", sval(g("route"))).strip()
        patent = sval(g("patent"))
        feats, names = split_feats(g("feat"))
        out.append({
            "row": i + 1,
            "route": route,
            "patent": patent,
            "patent_key": norm_patent(patent),
            "applicant": sval(g("applicant")),
            "year": parse_year(g("year")),
            "year_raw": sval(g("year")),
            "feats": feats,
            "feat_names": names,
            "feats_raw": sval(g("feat")),
            "problem": sval(g("problem")),
            "effect": sval(g("effect")),
            "evidence": sval(g("evidence")),
        })
    return out


# ---------- 计算 ----------

def analyze(patents, sim=SAME_SIM, this_year=None):
    this_year = int(this_year or date.today().year)
    problems = []

    def add(lv, cat, row, who, what, fix):
        problems.append({"lv": lv, "cat": cat, "row": row or 0,
                         "who": who or "—", "what": what, "fix": fix})

    # 按路线分组（保持表里第一次出现的顺序）
    order, groups = [], {}
    for p in patents:
        name = p["route"]
        if not name:
            add("✘", "route", p["row"], "—",
                "路线（技术路线）空着，这件专利不知道该归到哪条路线，没进对比",
                "补上路线名称；同一条路线在多行里写法要一样（别一会儿「热泵」一会儿「空气源热泵」）")
            continue
        if name not in groups:
            groups[name] = []
            order.append(name)
        groups[name].append(p)

    # 专利号：空、重复
    seen = {}
    for p in patents:
        if not p["patent_key"]:
            add("✘", "other", p["row"], p["route"] or "—",
                "专利号空着，重复和去重都查不了", "填上公开号或申请号，比如 CN201910001A")
            continue
        seen.setdefault(p["patent_key"], []).append(p)
    n_dup = 0
    for k, ps in seen.items():
        if len(ps) > 1:
            n_dup += 1
            rows = "、".join(f"第 {x['row']} 行" for x in ps)
            add("✘", "dup", ps[1]["row"], f"专利号 {ps[0]['patent']}",
                f"同一个专利号出现了 {len(ps)} 次（{rows}），重复的那条会被当成另一件专利，"
                "路线的专利数和特征都会被重复计入",
                "确认是不是重复录入：重复就删掉多余行；如果确实是两件专利，核对号码抄错了哪一位")

    # 年份
    for p in patents:
        if p["year"] is None:
            add("·", "year", p["row"], p["route"] or "—",
                "年份认不出" + (f"（原值「{short(p['year_raw'])}」）" if p["year_raw"] else "（空着）")
                + "，不算进年份跨度",
                "填四位年份，比如 2019；不确定可以先空着，别写「2020 左右」这种")
            continue
        if p["year"] < MIN_YEAR:
            add("✘", "year", p["row"], p["route"] or "—",
                f"年份 {p['year']} 早于 {MIN_YEAR} 年（中国专利法 1985 年施行），多半看错了，"
                "这一条不算进年份跨度",
                "核对申请年；如果是从检索报告抄的，看是不是抄了优先权年或者别国的年")
        elif p["year"] > this_year:
            add("✘", "year", p["row"], p["route"] or "—",
                f"年份 {p['year']} 晚于今年（{this_year}），还没发生，这一条不算进年份跨度",
                "核对年份；公开日还没到的专利也不该出现在已完成的技术路线里")

    # 特征、效果、证据
    for p in patents:
        if not p["feats"]:
            add("✘", "feature", p["row"], p["route"] or "—",
                "关键技术特征空着，这条专利进不了重合度计算，路线的特征集合会少一块",
                "按「高温蒸汽；换热盘管；温度闭环」这样用分号分开写，一个特征一个词，别写整句")
        eff, ev = p["effect"].strip(), p["evidence"].strip()
        if eff and not ev:
            add("✘", "evidence", p["row"], p["route"] or "—",
                f"技术效果「{short(eff)}」没写证据来源，效果没法核实",
                "补上证据来源：专利说明书实施例、第三方检测报告、论文、用户现场记录都行，写清哪一份")
        elif not eff and not ev:
            add("⚠", "effect", p["row"], p["route"] or "—",
                "技术效果和证据来源都空着，这条专利只能说「有」，不能说「有用」",
                "补上有数的效果（能耗降低 12%、升温快 30 秒）和对应的来源")
        elif not eff:
            add("⚠", "effect", p["row"], p["route"] or "—",
                "技术效果空着，只有来源没有结论", "补上有数的效果，一句就够")
        if not p["applicant"]:
            add("·", "other", p["row"], p["route"] or "—",
                "申请人空着，路线的申请人数会算少", "补上申请人；共同申请的写全")
        if not p["problem"]:
            add("·", "other", p["row"], p["route"] or "—",
                "解决的问题空着，写路线对比时讲不清这条路线在解决什么",
                "补一句话：这条路线针对的是什么技术问题")

    # 路线汇总
    routes = []
    for name in order:
        ps = groups[name]
        years = [p["year"] for p in ps if p["year"] is not None and MIN_YEAR <= p["year"] <= this_year]
        apps = []
        for p in ps:
            a = p["applicant"].strip()
            if a and a not in apps:
                apps.append(a)
        feats, names = set(), {}
        for p in ps:
            feats |= p["feats"]
            for k, v in p["feat_names"].items():
                names.setdefault(k, v)
        ymin = min(years) if years else None
        ymax = max(years) if years else None
        routes.append({
            "name": name, "n": len(ps), "ymin": ymin, "ymax": ymax,
            "span": (ymax - ymin) if years else None,
            "applicants": apps, "n_app": len(apps),
            "feats": feats, "feat_names": names, "n_feat": len(feats),
            "rows": [p["row"] for p in ps],
            "patents": [p["patent"] for p in ps],
        })

    # 两两重合度
    pairs = []
    for i in range(len(routes)):
        for j in range(i + 1, len(routes)):
            a, b = routes[i], routes[j]
            if not a["feats"] or not b["feats"]:
                pairs.append({"a": a["name"], "b": b["name"], "inter": 0, "union": 0,
                              "j": None, "same": False, "common": []})
                continue
            inter = a["feats"] & b["feats"]
            union = a["feats"] | b["feats"]
            jv = Decimal(len(inter)) / Decimal(len(union))
            same = jv > sim
            common = sorted(a["feat_names"].get(k, k) for k in inter)
            pairs.append({"a": a["name"], "b": b["name"], "inter": len(inter),
                          "union": len(union), "j": jv, "same": same, "common": common})
            if same:
                add("⚠", "sim", 0, f"{a['name']} / {b['name']}",
                    f"两条路线的关键技术特征重合度 {pct(jv)}（{len(inter)} 个共有、{len(union)} 个合计），"
                    f"超过阈值 {float(sim) * 100:.0f}%，算同质化",
                    "要么合成一条路线，要么把各自真正独有的特征补出来；"
                    "申请人不同不等于路线不同，重合度高的话对比结论站不住")

    # 单件路线
    for r in routes:
        if r["n"] == 1:
            add("⚠", "single", r["rows"][0], r["name"],
                f"路线「{r['name']}」只有 1 件专利，说明不了技术积累，也看不出年份跨度",
                "补上这条路线上的其他专利；如果确实只有一件，写进来时注明「样本少」")

    # 每条路线最像的那条
    for r in routes:
        best = None
        for x in pairs:
            if r["name"] not in (x["a"], x["b"]) or x["j"] is None:
                continue
            if best is None or x["j"] > best["j"]:
                best = x
        if best is None:
            r["like"], r["like_j"], r["like_same"] = "—", None, False
        else:
            r["like"] = best["b"] if best["a"] == r["name"] else best["a"]
            r["like_j"], r["like_same"] = best["j"], best["same"]

    problems.sort(key=lambda p: (LV_ORDER[p["lv"]], p["row"] or 0))
    valid_years = [p["year"] for p in patents if p["year"] and MIN_YEAR <= p["year"] <= this_year]
    all_apps = []
    for p in patents:
        a = p["applicant"].strip()
        if a and a not in all_apps:
            all_apps.append(a)

    return {
        "patents": patents, "routes": routes, "pairs": pairs, "problems": problems,
        "n_patent": len(patents), "n_route": len(routes), "n_dup": n_dup,
        "n_app": len(all_apps), "n_same": sum(1 for x in pairs if x["same"]),
        "ymin": min(valid_years) if valid_years else None,
        "ymax": max(valid_years) if valid_years else None,
        "sim": sim, "this_year": this_year,
        "n_bad_year": sum(1 for p in patents if p["year"] is not None
                          and (p["year"] < MIN_YEAR or p["year"] > this_year)),
        "n_single": sum(1 for r in routes if r["n"] == 1),
        "level": {lv: sum(1 for p in problems if p["lv"] == lv) for lv in ("✘", "⚠", "·")},
    }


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
        print("  ".join(pad(v, widths[i], right=(i > 0 and bool(re.fullmatch(r"-?[\d,.]+%?", str(v)))))
                       for i, v in enumerate(r)))


def yr(y):
    return str(y) if y else "—"


# ---------- Excel ----------

def _head(ws, row, head, fill, box, center):
    from openpyxl.styles import Font
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = Font(bold=True)
        c.fill = fill
        c.alignment = center
        c.border = box


def build_compare_xlsx(out, res, meta):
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
    ws.title = "路线对比"
    head = ["路线", "专利数", "最早年份", "最晚年份", "年份跨度", "申请人数", "特征数",
            "最像的路线", "最高重合度", "同质化"]
    ws.append([f"技术路线对比（{res['n_route']} 条路线、{res['n_patent']} 件专利，"
               f"重合度阈值 {float(res['sim']) * 100:.0f}%）"])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append([meta["note"]])
    ws.append(head)
    _head(ws, 3, head, head_fill, box, center)
    for i, r in enumerate(res["routes"], 4):
        ws.append([r["name"], r["n"], yr(r["ymin"]), yr(r["ymax"]),
                   r["span"] if r["span"] is not None else "—",
                   r["n_app"], r["n_feat"], r["like"],
                   float(q3(r["like_j"])) if r["like_j"] is not None else "—",
                   "是" if r["like_same"] else ""])
        for j in range(1, len(head) + 1):
            ws.cell(i, j).border = box
        ws.cell(i, 9).number_format = "0.000"
        if r["like_same"]:
            for j in range(1, len(head) + 1):
                ws.cell(i, j).fill = yellow
        if r["n"] == 1:
            ws.cell(i, 2).fill = red
    tot = 4 + len(res["routes"])
    ws.cell(tot, 1, "合计").font = Font(bold=True)
    ws.cell(tot, 2, res["n_patent"]).font = Font(bold=True)
    ws.cell(tot, 6, res["n_app"]).font = Font(bold=True)
    for j in (1, 2, 6):
        ws.cell(tot, j).fill = green
        ws.cell(tot, j).border = box
    for j, w in enumerate([18, 8, 10, 10, 10, 10, 8, 18, 11, 9], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("特征一览")
    head2 = ["路线", "专利数", "特征数", "关键技术特征（去重后）", "涉及专利号"]
    ws2.append(head2)
    _head(ws2, 1, head2, head_fill, box, center)
    for i, r in enumerate(res["routes"], 2):
        feats = "；".join(r["feat_names"].get(k, k) for k in sorted(r["feats"]))
        ws2.append([r["name"], r["n"], r["n_feat"], feats or "（空）",
                    "、".join(x for x in r["patents"] if x)])
        for j in range(1, len(head2) + 1):
            ws2.cell(i, j).border = box
            ws2.cell(i, j).alignment = Alignment(vertical="top", wrap_text=True)
    for j, w in enumerate([18, 8, 8, 62, 34], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    ws2.freeze_panes = "A2"

    ws3 = wb.create_sheet("口径说明")
    lines = [
        "一、这份表怎么来的",
        "    数据来源：" + meta["src"],
        "    路线 = 表里「路线」那一列；同一路线写成不同名字会被当成两条路线，跑之前先统一。",
        "    专利数 = 该路线下的记录条数；同一条路线同一件专利录了两次，会算成两件（问题清单里会点名）。",
        "    年份跨度 = 最晚年份 − 最早年份；年份越界（早于 1985 或晚于今年）的不算进跨度。",
        "    申请人数 = 该路线下去重后的申请人个数；共同申请的按写成一样才算一个人。",
        "",
        "二、特征和重合度",
        "    关键技术特征按分号（; 或 ；）分开，去空格、不分大小写，同一条路线的所有专利取并集。",
        "    重合度（Jaccard）= 两条路线共有的特征数 ÷ 两条路线特征并集的个数，取值 0–1。",
        f"    超过 {float(res['sim']) * 100:.0f}% 标同质化（--sim 可改）；只是字面重合，不代表技术实质相同。",
        "    一条路线的特征全空时，它和其他路线的重合度算不出来，矩阵里写「—」。",
        "",
        "三、这个技能不做什么",
        "    不做专利检索、不判断新颖性和创造性、不读专利全文；表里的专利号、申请人、年份要自己核对。",
        "    重合度高只能说明「说法像」，要不要合并路线、要不要规避，得由技术人员和法律人员判断。",
    ]
    for i, t in enumerate(lines, 1):
        ws3.cell(i, 1, t)
    ws3.column_dimensions["A"].width = 100

    wb.save(str(out))


def build_matrix_xlsx(out, res, meta):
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
    ws.title = "重合度矩阵"
    names = [r["name"] for r in res["routes"]]
    ws.cell(1, 1, "路线 ＼ 路线")
    ws.cell(1, 1).font = Font(bold=True)
    ws.cell(1, 1).fill = head_fill
    ws.cell(1, 1).border = box
    for j, n in enumerate(names, 2):
        c = ws.cell(1, j, n)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
        c.border = box
    idx = {}
    for x in res["pairs"]:
        idx[(x["a"], x["b"])] = x
        idx[(x["b"], x["a"])] = x
    for i, a in enumerate(names, 2):
        c = ws.cell(i, 1, a)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.border = box
        for j, b in enumerate(names, 2):
            cell = ws.cell(i, j)
            cell.border = box
            cell.alignment = center
            if a == b:
                cell.value = 1.0
                cell.number_format = "0.000"
                continue
            x = idx.get((a, b))
            if x is None or x["j"] is None:
                cell.value = "—"
                continue
            cell.value = float(q3(x["j"]))
            cell.number_format = "0.000"
            if x["same"]:
                cell.fill = yellow
    for j, w in enumerate([20] + [14] * len(names), 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "B2"

    ws2 = wb.create_sheet("两两重合")
    head2 = ["路线 A", "路线 B", "共有特征", "特征并集", "重合度", "是否同质化", "共有的特征"]
    ws2.append(head2)
    _head(ws2, 1, head2, head_fill, box, center)
    rows = sorted([x for x in res["pairs"]], key=lambda x: (-(x["j"] or 0), x["a"], x["b"]))
    for i, x in enumerate(rows, 2):
        ws2.append([x["a"], x["b"], x["inter"], x["union"],
                    float(q3(x["j"])) if x["j"] is not None else "—",
                    "是" if x["same"] else "",
                    "；".join(x["common"]) if x["common"] else ("（算不出：有路线特征为空）" if x["j"] is None else "无")])
        for j in range(1, len(head2) + 1):
            ws2.cell(i, j).border = box
            ws2.cell(i, j).alignment = Alignment(vertical="top", wrap_text=True)
            if x["same"]:
                ws2.cell(i, j).fill = yellow
        ws2.cell(i, 5).number_format = "0.000"
    for j, w in enumerate([18, 18, 10, 10, 10, 11, 56], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    ws2.freeze_panes = "A2"

    ws3 = wb.create_sheet("说明")
    lines = [
        "重合度（Jaccard）= 两条路线共有的特征数 ÷ 两条路线特征并集的个数。",
        f"超过 {float(res['sim']) * 100:.0f}% 标黄，算同质化（--sim 可改，比如 --sim 0.45 会更敏感）。",
        "对角线的 1.000 是自己和自己，没有意义，只是占位。",
        "「—」表示其中一条路线一件专利都没写关键技术特征，算不出重合度。",
        "特征按字面对比：同一个意思写成两个词（「换热盘管」和「换热管」）不算重合，统一写法很重要。",
        "",
        "怎么看这张表：",
        "  1. 先看有没有标黄的对子，有就说明两条路线在技术特征上很难分家。",
        "  2. 再看所有对子的重合度分布：普遍在 0.4 以上，说明整张表的特征写得太笼统。",
        "  3. 重合度低不一定是好路线，可能是特征没写全，回头补特征说明。",
    ]
    for i, t in enumerate(lines, 1):
        ws3.cell(i, 1, t)
    ws3["A1"].font = Font(bold=True, size=12)
    ws3.column_dimensions["A"].width = 90

    wb.save(str(out))


def build_summary_xlsx(out, res, meta):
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
    ws.title = "总览"
    head = ["项目", "数值", "说明"]
    ws.append(head)
    _head(ws, 1, head, head_fill, box, center)
    rows = [
        ("专利条数", res["n_patent"], "表里有内容的行数（含重复录入的行）"),
        ("路线数", res["n_route"], "「路线」列去重后的个数"),
        ("年份区间", f"{yr(res['ymin'])}–{yr(res['ymax'])}", "只算 1985 年到今年之间的年份"),
        ("申请人总数", res["n_app"], "全表去重后的人数 / 单位数"),
        ("路线对", len(res["pairs"]), "两两组合的个数 = n ×（n − 1）÷ 2"),
        ("重合度阈值", f"{float(res['sim']) * 100:.0f}%", "超过这个数标同质化（--sim 可改）"),
        ("同质化对", res["n_same"], "标 ⚠ 的路线对子"),
        ("专利号重复", res["n_dup"], "同一个专利号出现两次以上的组数"),
        ("年份越界", res["n_bad_year"], "早于 1985 或晚于今年的条数"),
        ("单件路线", res["n_single"], "只有 1 件专利的路线数"),
        ("问题条数", len(res["problems"]),
         f"✘ {res['level']['✘']} 条、⚠ {res['level']['⚠']} 条、· {res['level']['·']} 条"),
    ]
    for i, (a, b, c) in enumerate(rows, 2):
        ws.append([a, b, c])
        for j in (1, 2, 3):
            ws.cell(i, j).border = box
    for j, w in enumerate([16, 14, 52], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("问题清单")
    head2 = ["级别", "行号", "对象", "问题", "怎么改"]
    ws2.append(head2)
    _head(ws2, 1, head2, head_fill, box, center)
    for i, p in enumerate(res["problems"], 2):
        ws2.append([p["lv"], p["row"] or "", p["who"], p["what"], p["fix"]])
        fill = red if p["lv"] == "✘" else (yellow if p["lv"] == "⚠" else None)
        for j in range(1, len(head2) + 1):
            ws2.cell(i, j).border = box
            ws2.cell(i, j).alignment = Alignment(vertical="top", wrap_text=True)
            if fill:
                ws2.cell(i, j).fill = fill
    for j, w in enumerate([6, 7, 24, 52, 52], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    ws2.freeze_panes = "A2"

    ws3 = wb.create_sheet("按路线看问题")
    head3 = ["路线", "专利数", "问题数", "✘", "⚠", "·"]
    ws3.append(head3)
    _head(ws3, 1, head3, head_fill, box, center)
    for i, r in enumerate(res["routes"], 2):
        mine = [p for p in res["problems"] if p["who"] == r["name"]]
        ws3.append([r["name"], r["n"], len(mine),
                    sum(1 for p in mine if p["lv"] == "✘"),
                    sum(1 for p in mine if p["lv"] == "⚠"),
                    sum(1 for p in mine if p["lv"] == "·")])
        for j in range(1, len(head3) + 1):
            ws3.cell(i, j).border = box
    for i in range(2, 2 + len(res["routes"])):
        if (ws3.cell(i, 4).value or 0) > 0:
            for j in range(1, len(head3) + 1):
                ws3.cell(i, j).fill = red
    for j, w in enumerate([20, 8, 8, 6, 6, 6], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w

    ws4 = wb.create_sheet("结论")
    lines = ["一、路线格局"]
    for r in sorted(res["routes"], key=lambda x: (-x["n"], x["name"])):
        span = f"{yr(r['ymin'])}–{yr(r['ymax'])}" if r["ymin"] else "年份都越界或没填"
        lines.append(f"    {r['name']}：{r['n']} 件、{r['n_app']} 个申请人、{r['n_feat']} 个特征、{span}")
    lines.append("")
    lines.append("二、同质化")
    same = [x for x in res["pairs"] if x["same"]]
    if same:
        for x in same:
            lines.append(f"    {x['a']} 与 {x['b']} 重合 {pct(x['j'])}，共有的特征：{'；'.join(x['common']) or '无'}")
    else:
        lines.append(f"    没有超过 {float(res['sim']) * 100:.0f}% 的路线对子。")
    lines.append("")
    lines.append("三、要先处理的")
    bad = [p for p in res["problems"] if p["lv"] == "✘"]
    if bad:
        for p in bad[:10]:
            where = f"第 {p['row']} 行" if p["row"] else "汇总"
            lines.append(f"    {where}　{p['who']}　{p['what']}")
        if len(bad) > 10:
            lines.append(f"    （还有 {len(bad) - 10} 条，见「问题清单」）")
    else:
        lines.append("    没有必须改的。")
    lines.append("")
    lines.append("四、注意")
    lines.append("    重合度只是字面重合；路线能不能合并、要不要规避，得技术人员看专利全文再定。")
    lines.append("    这个技能不检索专利、不判断新颖性，表里的专利号要自己核对。")
    for i, t in enumerate(lines, 1):
        c = ws4.cell(i, 1, t)
        if t and (t.startswith("一、") or t.startswith("二、") or t.startswith("三、") or t.startswith("四、")):
            c.font = Font(bold=True, size=11)
    ws4.column_dimensions["A"].width = 100

    wb.save(str(out))


def build_summary(res, meta):
    print(f"共 {res['n_patent']} 件专利、{res['n_route']} 条路线；"
          f"有效年份 {yr(res['ymin'])}–{yr(res['ymax'])}；申请人 {res['n_app']} 个")

    print("\n一、路线对比")
    rows = []
    for r in res["routes"]:
        rows.append([r["name"], r["n"], yr(r["ymin"]), yr(r["ymax"]),
                     r["span"] if r["span"] is not None else "—",
                     r["n_app"], r["n_feat"]])
    if rows:
        print_table(["路线", "专利数", "最早", "最晚", "跨度", "申请人", "特征数"], rows)

    print(f"\n二、路线间特征重合（超过 {float(res['sim']) * 100:.0f}% 算同质化）")
    pairs = [x for x in res["pairs"] if x["j"] is not None]
    pairs.sort(key=lambda x: (-x["j"], x["a"], x["b"]))
    rows = []
    for x in pairs[:8]:
        rows.append([x["a"], x["b"], x["inter"], x["union"], pct(x["j"]),
                     "⚠ 同质化" if x["same"] else ""])
    if rows:
        print_table(["路线 A", "路线 B", "共有", "合并", "重合度", "标记"], rows)
        if len(pairs) > 8:
            print(f"  （共 {len(pairs)} 对，只列最像的 8 对，全部见「特征矩阵.xlsx」）")
    else:
        print("  没有能算重合度的路线对（至少两条路线要有关键技术特征）。")

    bad = res["level"]["✘"]
    warn = res["level"]["⚠"]
    info = res["level"]["·"]
    print(f"\n三、检查：✘ {bad} 条、⚠ {warn} 条、· {info} 条")
    for p in res["problems"][:8]:
        where = f"第 {p['row']} 行" if p["row"] else "汇总"
        print(f"  {p['lv']} {where}　{p['who']}　{p['what']}")
    if len(res["problems"]) > 8:
        print(f"  （还有 {len(res['problems']) - 8} 条，见「汇总.xlsx」问题清单）")
    if not res["problems"]:
        print("  没发现问题。")


# ---------- 命令 ----------

def sim_value(a):
    try:
        sim = Decimal(str(getattr(a, "sim", SAME_SIM)))
    except (InvalidOperation, ValueError):
        raise hk.UserError(f"--sim 要写 0 到 1 之间的小数（比如 0.6）：{getattr(a, 'sim', '')}")
    if not (Decimal(0) <= sim <= Decimal(1)):
        raise hk.UserError(f"--sim 要在 0 到 1 之间：{sim}")
    return sim


def year_value(a):
    raw = getattr(a, "year", None)
    if not raw:
        return date.today().year
    y = parse_year(raw)
    if y is None or not (2000 <= y <= 2200):
        raise hk.UserError(f"--year 要写四位年份（比如 2026）：{raw}")
    return y


def load_book(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    sheets = open_book(f, a.sheet)
    if a.sheet:
        name, rows = sheets[0]
    else:
        best = (-1, None)
        for nm, rows in sheets:
            _, _, sc = find_pat_header(rows)
            if sc > best[0]:
                best = (sc, (nm, rows))
        if best[0] < 0:
            raise hk.UserError("没找到技术路线表：表头里要有「路线」和「专利号」两列")
        name, rows = best[1]
    hrow, cols, sc = find_pat_header(rows)
    if hrow is None:
        raise hk.UserError(f"「{name}」里没找到技术路线表头：需要「路线」和「专利号」两列，"
                           "表头放在前几行，别合并单元格")
    return f, name, rows, hrow, cols


def cmd_compare(a):
    sim, this_year = sim_value(a), year_value(a)
    f, sheet, rows, hrow, cols = load_book(a)
    patents = parse_rows(rows, hrow, cols)
    if not patents:
        raise hk.UserError(f"「{sheet}」里只有表头，没有专利记录；先跑 sample 看看表该怎么填")
    res = analyze(patents, sim, this_year)

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    x1 = hk.new_path(out_dir / "路线对比表.xlsx")
    x2 = hk.new_path(out_dir / "特征矩阵.xlsx")
    x3 = hk.new_path(out_dir / "汇总.xlsx")
    meta = {
        "src": f"{f.name}（工作表「{sheet}」），{res['n_patent']} 条记录",
        "note": (f"数据来源：{f.name}（工作表「{sheet}」）；重合度阈值 {float(sim) * 100:.0f}%；"
                 f"年份按 1985–{this_year} 核对。特征重合只是字面对比，不代表技术实质相同。"),
    }
    build_compare_xlsx(x1, res, meta)
    build_matrix_xlsx(x2, res, meta)
    build_summary_xlsx(x3, res, meta)

    print(f"读表：{f.name}（工作表「{sheet}」）")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(PAT_NAME[r] for r in PAT_ORDER if r in cols))
    build_summary(res, meta)
    print("\n已生成：")
    print(f"  {x1}")
    print("    路线对比（路线 × 专利数、年份跨度、申请人数、特征数）+ 特征一览 + 口径说明")
    print(f"  {x2}")
    print("    特征矩阵（路线两两重合度，标黄的是同质化）+ 两两重合明细")
    print(f"  {x3}")
    print("    总览 + 问题清单（✘ 必须改、⚠ 留意、· 看一眼）+ 按路线看问题 + 结论")
    print("\n改过技术路线表之后重新跑，同名文件不覆盖，会自动加 _2。")
    return 0


def check_file(a):
    sim, this_year = sim_value(a), year_value(a)
    f, sheet, rows, hrow, cols = load_book(a)
    patents = parse_rows(rows, hrow, cols)
    if not patents:
        raise hk.UserError(f"「{sheet}」里只有表头，没有专利记录")
    res = analyze(patents, sim, this_year)
    print(f"体检：{f.name}（工作表「{sheet}」）")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(PAT_NAME[r] for r in PAT_ORDER if r in cols))
    print(f"共 {res['n_patent']} 件专利、{res['n_route']} 条路线；"
          f"有效年份 {yr(res['ymin'])}–{yr(res['ymax'])}；申请人 {res['n_app']} 个")
    print("只列问题，不出文件；改完表再跑 compare。\n")
    for k, cat in enumerate(CHECK_CATS, 1):
        mine = [p for p in res["problems"] if p["cat"] == cat]
        print(f"{k}、{CAT_LABEL[cat]}：{len(mine)} 条")
        if not mine:
            print("    没有。")
            continue
        for p in mine:
            where = f"第 {p['row']} 行" if p["row"] else "汇总"
            print(f"    {p['lv']} {where}　{p['who']}　{p['what']}")
    print(f"\n结论：✘ {res['level']['✘']} 条要先改，⚠ {res['level']['⚠']} 条看着办，"
          f"· {res['level']['·']} 条顺手补。改完跑 compare 出表。")
    return 0


def cmd_check(a):
    if getattr(a, "file", None):
        return check_file(a)
    print("内置例子自检（专利技术路线对比）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    Y = date.today().year

    def P(row, route, patent, applicant, year, feats,
          problem="解决某技术问题", effect="效率提升 20%", evidence="检测报告"):
        fs, names = split_feats(feats)
        return {"row": row, "route": route, "patent": patent,
                "patent_key": norm_patent(patent), "applicant": applicant,
                "year": year, "year_raw": str(year) if year else "",
                "feats": fs, "feat_names": names, "feats_raw": feats,
                "problem": problem, "effect": effect, "evidence": evidence}

    print("\n例子 1：3 条路线、4 件专利，两条路线特征完全一样")
    base = [
        P(3, "甲路线", "CN1001", "A 公司", Y - 5, "甲特征；乙特征"),
        P(4, "甲路线", "CN1002", "B 公司", Y - 3, "甲特征；丙特征"),
        P(5, "乙路线", "CN1003", "A 公司", Y - 4, "甲特征；乙特征；丙特征"),
        P(6, "丙路线", "CN1004", "C 公司", Y - 2, "丁特征"),
    ]
    r = analyze(base, Decimal("0.6"), Y)
    ok(r["n_patent"] == 4 and r["n_route"] == 3,
       f"4 件专利、3 条路线（实际 {r['n_patent']} 件、{r['n_route']} 条）")
    jia = r["routes"][0]
    ok(jia["n"] == 2 and jia["n_app"] == 2,
       f"甲路线 2 件、2 个申请人（实际 {jia['n']} 件、{jia['n_app']} 个）")
    ok(jia["span"] == 2 and jia["ymin"] == Y - 5 and jia["ymax"] == Y - 3,
       f"甲路线年份 {Y - 5}–{Y - 3}、跨度 2 年（实际 {jia['ymin']}–{jia['ymax']}、{jia['span']}）")
    ok(jia["n_feat"] == 3,
       f"甲路线特征并集 {{甲,乙,丙}} 共 3 个（实际 {jia['n_feat']}）")
    pair = next(x for x in r["pairs"] if {x["a"], x["b"]} == {"甲路线", "乙路线"})
    ok(pair["inter"] == 3 and pair["union"] == 3 and pair["j"] == 1,
       f"甲与乙 J = 3 ÷ 3 = 1.000（实际 {pair['inter']}/{pair['union']}）")
    ok(pair["same"] and r["n_same"] == 1,
       f"J = 1.000 > 0.6 标同质化，同质化对 1（实际 {r['n_same']}）")
    ok(all(not x["same"] for x in r["pairs"] if {x["a"], x["b"]} in
           ({"甲路线", "丙路线"}, {"乙路线", "丙路线"})),
       "甲、乙和丙路线没有共有特征 → J = 0，不标同质化")
    ok(r["n_app"] == 3, f"全表申请人 A、B、C 共 3 个（实际 {r['n_app']}）")

    print("\n例子 2：阈值边界——J = 0.5 时 0.5 不标，0.49 标")
    b2 = [P(3, "甲路线", "CN2001", "A 公司", 2020, "甲；乙"),
          P(4, "乙路线", "CN2002", "B 公司", 2020, "甲；乙；丙；丁")]
    r2 = analyze(b2, Decimal("0.5"), Y)
    x = r2["pairs"][0]
    ok(x["inter"] == 2 and x["union"] == 4 and x["j"] == Decimal("0.5"),
       f"2 个共有、4 个并集 → J = 0.500（实际 {x['inter']}/{x['union']}）")
    ok(not x["same"], "重合度正好等于阈值 0.5 不标同质化（要严格大于）")
    ok(analyze(b2, Decimal("0.49"), Y)["pairs"][0]["same"], "阈值改 0.49 → 0.500 > 0.49，标同质化")

    print("\n例子 3：专利号重复（写法大小写、空格不同也算同一件）")
    r3 = analyze([P(3, "甲路线", "CN1001", "A 公司", 2020, "甲特征；乙特征"),
                  P(4, "甲路线", "cn 1001", "A 公司", 2021, "甲特征；乙特征")], Decimal("0.6"), Y)
    ok(r3["n_dup"] == 1, f"重复 1 组（实际 {r3['n_dup']}）")
    ok(any(p["cat"] == "dup" and p["lv"] == "✘" and p["row"] == 4 for p in r3["problems"]),
       "第 4 行报 ✘ 专利号重复")

    print("\n例子 4：年份越界——1984 和今年 +1 都要报，1985 和今年不报")
    r4 = analyze([P(3, "甲路线", "CN3001", "A 公司", 1984, "甲特征"),
                  P(4, "乙路线", "CN3002", "B 公司", Y + 1, "乙特征"),
                  P(5, "丙路线", "CN3003", "C 公司", 1985, "丙特征"),
                  P(6, "丁路线", "CN3004", "D 公司", Y, "丁特征")], Decimal("0.6"), Y)
    ybad = [p for p in r4["problems"] if p["cat"] == "year" and p["lv"] == "✘"]
    ok(len(ybad) == 2, f"年份越界 2 条（实际 {len(ybad)}）")
    ok(any(p["row"] == 3 for p in ybad), "1984 报早于 1985")
    ok(any(p["row"] == 4 for p in ybad), f"{Y + 1} 报晚于今年 {Y}")
    ok(not any(p["row"] in (5, 6) and p["lv"] == "✘" for p in r4["problems"]),
       f"1985 和 {Y} 都在范围内，不报")
    ok(r4["routes"][0]["span"] is None,
       "只有 1984 一条的甲路线，没有有效年份，跨度算不出来（—）")

    print("\n例子 5：特征为空、效果有但没证据、效果和证据都空")
    r5 = analyze([P(3, "甲路线", "CN4001", "A 公司", 2020, "", effect="效率提升 20%", evidence=""),
                  P(4, "乙路线", "CN4002", "B 公司", 2020, "乙特征", effect="", evidence=""),
                  P(5, "丙路线", "CN4003", "C 公司", 2020, "丙特征",
                    effect="", evidence="用户现场记录")], Decimal("0.6"), Y)
    ok(any(p["cat"] == "feature" and p["lv"] == "✘" and p["row"] == 3 for p in r5["problems"]),
       "第 3 行特征为空 → ✘")
    ok(any(p["cat"] == "evidence" and p["lv"] == "✘" and p["row"] == 3 for p in r5["problems"]),
       "第 3 行效果有、证据空 → ✘ 效果无证据")
    ok(any(p["cat"] == "effect" and p["lv"] == "⚠" and p["row"] == 4 for p in r5["problems"]),
       "第 4 行效果和证据都空 → ⚠")
    ok(any(p["cat"] == "effect" and p["lv"] == "⚠" and p["row"] == 5 for p in r5["problems"]),
       "第 5 行有效果来源、没效果 → ⚠")
    ok(all(x["j"] is None for x in r5["pairs"] if "甲路线" in (x["a"], x["b"])),
       "甲路线特征为空，涉及它的 2 对重合度算不出（—），不硬凑 0")
    ok(next(x for x in r5["pairs"] if {x["a"], x["b"]} == {"乙路线", "丙路线"})["j"] == 0,
       "乙、丙两条有特征的路线照常算，没有共有特征 → 0")

    print("\n例子 6：单件路线")
    r6 = analyze([P(3, "孤路线", "CN5001", "A 公司", 2020, "甲特征")], Decimal("0.6"), Y)
    ok(any(p["cat"] == "single" and p["lv"] == "⚠" for p in r6["problems"]),
       "只有 1 件的路线报 ⚠ 单件路线")
    ok(r6["n_single"] == 1, f"单件路线 1 条（实际 {r6['n_single']}）")

    print("\n例子 7：路线空着 → 不参与对比，单独报 ✘")
    r7 = analyze([P(3, "", "CN6001", "A 公司", 2020, "甲特征"),
                  P(4, "甲路线", "CN6002", "B 公司", 2021, "甲特征")], Decimal("0.6"), Y)
    ok(any(p["cat"] == "route" and p["lv"] == "✘" for p in r7["problems"]),
       "路线为空报 ✘")
    ok(r7["n_route"] == 1 and r7["n_patent"] == 2,
       f"只有 1 条路线，但专利条数还是 2（实际 {r7['n_route']} 条、{r7['n_patent']} 件）")

    print()
    if fails:
        print(f"✘ {len(fails)} 项没通过：")
        for m in fails:
            print("  - " + m)
        return 1
    print("✔ 全部通过：汇总、跨度、申请人数、Jaccard、阈值边界、重复、年份、空值、单件路线都算对了。")
    return 0


SAMPLE_ROWS = [
    ("蒸汽直热", "CN201910001A", "华东热工", 2019, "高温蒸汽；换热盘管；温度闭环；分段控温",
     "升温慢、温度不稳", "升温时间缩短 30%，温差 ±1℃", "《热工技术》2019 年第 4 期"),
    ("蒸汽直热", "CN201910001A", "华东热工", 2020, "高温蒸汽；换热盘管",
     "控温不准", "温差控制在 ±1℃", "专利说明书实施例"),
    ("蒸汽直热", "CN202110003A", "恒达设备", 2021, "分段控温；温度闭环",
     "能耗高", "单位能耗降低 12%", "第三方检测报告"),
    ("蒸汽直热", "CN202210004A", "恒达设备", 2022, "高温蒸汽；换热盘管",
     "结垢快", "清洗周期延长一倍", "用户现场记录"),
    ("空气源热泵", "CN201910005A", "蓝天新能源", 2019, "高温蒸汽；换热盘管；温度闭环",
     "低温启动难", "-15℃ 正常启动", "第三方检测报告"),
    ("空气源热泵", "CN202010006A", "蓝天新能源", 2020, "高温蒸汽；换热盘管；温度闭环",
     "低温制热衰减", "制热量提升 20%", "试验数据汇总"),
    ("空气源热泵", "CN202110007A", "恒达设备", 2021, "高温蒸汽；换热盘管；温度闭环",
     "除霜频繁", "除霜间隔延长一倍", "用户反馈单"),
    ("电磁感应", "CN201910008A", "绿源电器", 2019, "电磁线圈；快速升温",
     "升温慢", "5 秒升到 80℃", ""),
    ("电磁感应", "CN202110009A", "绿源电器", 2021, "功率调节；安全保护",
     "功率不可调", "功率连续可调", "企业内部测试记录"),
    ("微波干燥", "CN202010010A", "华东热工", 2020, "微波谐振腔；腔体密封",
     "干燥不均", "含水率偏差 ≤2%", "第三方检测报告"),
    ("真空冷冻", "CN201810010A", "冰源科技", 1983, "",
     "冻结速度慢", "", ""),
    ("真空冷冻", "CN202310011A", "冰源科技", None, "真空腔体；低温捕水",
     "能耗高", "能耗降低 20%", "试验记录"),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    this_year = year_value(a)
    out = Path(a.out).expanduser() if a.out else Path.cwd() / "技术路线表.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "技术路线表.xlsx"
    out = hk.new_path(out)

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    wb = Workbook()
    ws = wb.active
    ws.title = "技术路线"
    ws["A1"] = "技术路线表（示例，专利号、申请人都是编的）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["路线", "专利号", "申请人", "年份", "关键技术特征", "解决的问题", "技术效果", "证据来源"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, (route, no, app, year, feat, problem, effect, ev) in enumerate(SAMPLE_ROWS, 4):
        y = this_year + 1 if year is None else year
        for j, v in enumerate([route, no, app, y, feat, problem, effect, ev], 1):
            ws.cell(i, j, v)
    for j, w in enumerate([14, 16, 14, 8, 40, 18, 26, 24], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("说明")
    ws2["A1"] = "这份示例故意留了这些情况"
    ws2["A1"].font = Font(bold=True, size=12)
    lines = [
        "12 条记录、5 条路线：蒸汽直热 4 件、空气源热泵 3 件、电磁感应 2 件、微波干燥 1 件、真空冷冻 2 件。",
        "专利号重复 1 组：CN201910001A 在第 4、5 行各一次。",
        "特征为空 1 条：真空冷冻第 13 行（1983 年那条）。",
        "效果无证据 1 条：电磁感应 CN201910008A（第 10 行）有技术效果、证据来源空着。",
        "技术效果和证据来源都空 1 条：真空冷冻第 13 行。",
        "年份越界 2 条：第 13 行 1983（早于 1985）、第 14 行今年 +1（晚于今年）。",
        "单件路线 1 条：微波干燥只有 1 件。",
        "同质化 1 对：蒸汽直热和空气源热泵的特征集合是 {高温蒸汽, 换热盘管, 温度闭环} 与"
        " {高温蒸汽, 换热盘管, 温度闭环, 分段控温}，重合度 3 ÷ 4 = 0.750，超过 0.60。",
        "跑 compare 技术路线表.xlsx 看三份表；跑 check 技术路线表.xlsx 先看问题。",
    ]
    for i, t in enumerate(lines, 3):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 96

    wb.save(str(out))
    print(f"已存：{out}（技术路线 12 条 + 说明）")
    print("故意留的：专利号重复 1 组、特征为空 1 条、效果无证据 1 条、技术效果和证据都空 1 条、"
          "年份越界 2 条、单件路线 1 条、同质化 1 对（重合度 0.750）。")
    print("\n接着跑：compare 技术路线表.xlsx　（默认重合度超过 0.60 算同质化）")
    print("　　　　compare 技术路线表.xlsx --sim 0.45　（阈值调低，能看出更多相近的路线）")
    print("　　　　check 技术路线表.xlsx　（只列问题，不出文件）")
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
        if _D(1) / _D(3) > _D("0.34"):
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
    p = argparse.ArgumentParser(prog="zljs.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("compare", help="出路线对比表、特征矩阵、汇总三份 Excel")
    c.add_argument("file", help="技术路线表（xlsx/csv）")
    c.add_argument("--sheet", help="路线表在 Excel 的第几张表")
    c.add_argument("--sim", default=str(SAME_SIM),
                   help="特征重合度超过多少算同质化，默认 0.6，写 0 到 1 之间的小数")
    c.add_argument("--year", help="按哪一年核对年份越界（默认今年）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="不带文件时自检算法；带文件时体检，只列问题不出文件")
    c.add_argument("file", nargs="?", help="技术路线表（可省）")
    c.add_argument("--sheet", help="路线表在 Excel 的第几张表")
    c.add_argument("--sim", default=str(SAME_SIM), help="同质化阈值，默认 0.6")
    c.add_argument("--year", help="按哪一年核对年份越界（默认今年）")

    c = s.add_parser("sample", help="造示例：12 条技术路线记录，含重号、越界、空特征、单件路线")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    c.add_argument("--year", help="示例里「今年 +1」按哪一年算（默认今年）")
    return hk.run(p, {"compare": cmd_compare, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
