"""老师用的试卷分析：成绩表（每人每题得分）→ 平均分、得分率、难度、区分度、知识点、分数段、每人薄弱知识点。
不出排名，学生按原表顺序；AI 读的 md 里只有代号。"""
from __future__ import annotations

import json
import math
import re
import statistics as st
from collections import defaultdict
from pathlib import Path

import hw_word as hw

TEMPLATE, OUT_XLSX, OUT_MD, MAP_NAME = "成绩表.xlsx", "试卷分析.xlsx", "试卷分析.md", "对照表_请勿发给AI.json"
SCORE_SHEET, ITEM_SHEET = "小题得分", "题目"
NAME_HEADS = ("姓名", "学生姓名", "学生", "名字", "考生姓名")
TOTAL_HEADS = ("总分", "合计", "总成绩", "原始分")
ABSENT = {"缺考", "缺", "缺席", "请假", "免考", "病假", "事假"}
_ITEM = re.compile(r"^(?:第\s*)?(?:[TtQq]\s*)?(\d{1,3}(?:\s*[(（]\s*\d{1,2}\s*[)）]|[.\-]\d{1,2})?)\s*(?:小?题)?\s*(?:[(（]\s*\d+(?:\.\d+)?\s*分\s*[)）])?$")
BANDS = ((0.9, "90% 及以上"), (0.8, "80%～90%"), (0.7, "70%～80%"), (0.6, "60%～70%"), (0.0, "60% 以下"))
LOW_DIFF, LOW_DISC, HIGH_ZERO = 0.4, 0.2, 0.3
WEAK = 0.6


class Problems:
    def __init__(self):
        self.bad, self.warn, self.rank_cols, self.same = [], [], [], []


def item_label(v) -> str | None:
    if v is None:
        return None
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return str(int(v)) if float(v).is_integer() and v > 0 else None
    m = _ITEM.match(str(v).strip())
    if not m:
        return None
    s = re.sub(r"\s+", "", m[1]).replace("（", "(").replace("）", ")")
    return re.sub(r"[.\-](\d+)$", r"(\1)", s)


def _num(v):
    if v is None or (isinstance(v, str) and not v.strip()):
        return None
    if isinstance(v, bool):
        raise ValueError
    if isinstance(v, (int, float)):
        return float(v)
    return float(str(v).strip().replace("，", "."))


def _txt(v) -> str:
    return "" if v is None else (str(int(v)) if isinstance(v, float) and v.is_integer() else str(v)).strip()


def fmt(x: float, nd=2) -> str:
    s = f"{x:.{nd}f}".rstrip("0").rstrip(".")
    return "0" if s in ("-0", "") else s


def pct(x: float) -> str:
    return f"{x * 100:.1f}%"

# ---------------------------------------------------------------- 模板


def write_template(p: Path, n_items: int = 20):
    from openpyxl import Workbook
    from openpyxl.styles import Font
    wb = Workbook()
    ws = wb.active
    ws.title = SCORE_SHEET
    ws.append(["姓名", *[str(i) for i in range(1, n_items + 1)]])
    ws.freeze_panes = "B2"
    it = wb.create_sheet(ITEM_SHEET)
    it.append(["题号", "分值", "知识点", "题型"])
    for i in range(1, n_items + 1):
        it.append([str(i), None, None, None])
    note = wb.create_sheet("说明")
    for line in ("「小题得分」：一个学生一行，第一列姓名，后面每题一列，填这题得了几分。缺考的在第一道题那格写「缺考」。",
                 "阅卷系统导出的表可以直接贴进来：表头写成 1、第1题、T1、Q1 都认得；学号、班级、总分这些列可以留着。",
                 "「题目」：每题一行，题号和「小题得分」的表头对上，分值必填，知识点建议填（几个知识点用顿号隔开）。",
                 "题目多于 20 道的话往后加列、加行就行；不要加排名列，分析里也不会出排名。"):
        note.append([line])
    note.column_dimensions["A"].width = 100
    for s in (ws, it):
        for c in s[1]:
            c.font = Font(bold=True)
    p.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(p))

# ---------------------------------------------------------------- 读表


def _find_header(ws, P: Problems):
    for r in range(1, min(ws.max_row, 8) + 1):
        row = [c.value for c in ws[r]]
        name_col = next((i for i, v in enumerate(row) if _txt(v) in NAME_HEADS), None)
        items = [(i, item_label(v)) for i, v in enumerate(row) if i != name_col and item_label(v)]
        if len(items) >= 2:
            return r, row, name_col, items
    raise hw.UserError(f"「{ws.title}」前 8 行里找不到题号表头（1、第1题、T1 这样的列）")


def read_table(path: Path):
    from openpyxl import load_workbook
    P = Problems()
    try:
        wb = load_workbook(str(path), data_only=True, read_only=False)
    except Exception as e:  # noqa: BLE001
        raise hw.UserError(f"{path.name} 打不开（{type(e).__name__}）：要是 .xlsx，WPS 的表请另存为 .xlsx") from None
    ws = wb[SCORE_SHEET] if SCORE_SHEET in wb.sheetnames else wb.worksheets[0]
    hr, head, name_col, items = _find_header(ws, P)
    labels = [lb for _, lb in items]
    dup = sorted({x for x in labels if labels.count(x) > 1})
    if dup:
        P.bad.append(("表头", f"题号重复：{'、'.join(dup)}"))
    if name_col is None:
        P.warn.append(("表头", "没有「姓名」列，学生按行号称呼"))
    total_col = next((i for i, v in enumerate(head) if _txt(v) in TOTAL_HEADS), None)
    rank_cols = [_txt(v) for v in head if re.search(r"排名|名次|排序", _txt(v))]
    if rank_cols:
        P.warn.append(("表头", f"表里有 {len(rank_cols)} 列是排序用的，分析里不用，也不输出"))
        P.rank_cols = rank_cols
    meta = {}
    if ITEM_SHEET in wb.sheetnames:
        it = wb[ITEM_SHEET]
        ih = [_txt(c.value) for c in it[1]]
        col = {k: next((i for i, v in enumerate(ih) if v in names), None)
               for k, names in (("no", ("题号", "题目", "题")), ("full", ("分值", "满分", "总分值")),
                                ("kp", ("知识点", "考点")), ("type", ("题型",)))}
        if col["no"] is None or col["full"] is None:
            P.bad.append(("「题目」表", "第一行要有「题号」和「分值」两列"))
        else:
            for r, row in enumerate(it.iter_rows(min_row=2, values_only=True), 2):
                lb = item_label(row[col["no"]] if col["no"] < len(row) else None)
                if not lb:
                    continue
                try:
                    full = _num(row[col["full"]] if col["full"] < len(row) else None)
                except ValueError:
                    full = -1
                kp = _txt(row[col["kp"]]) if col["kp"] is not None and col["kp"] < len(row) else ""
                tp = _txt(row[col["type"]]) if col["type"] is not None and col["type"] < len(row) else ""
                meta[lb] = {"full": full, "kp": [k for k in re.split(r"[、,，;；/]+", kp) if k.strip()], "type": tp, "row": r}
    else:
        P.bad.append(("「题目」表", "没有「题目」这张表：每题的分值要写在这里（运行 new 名称 --class 有模板）"))
    for lb in labels:
        m = meta.get(lb)
        if ITEM_SHEET in wb.sheetnames and not m:
            P.bad.append((f"第 {lb} 题", "「题目」表里没有这题，分值不知道"))
        elif m and (m["full"] is None or m["full"] <= 0):
            P.bad.append((f"第 {lb} 题", f"「题目」表第 {m['row']} 行分值没写或不是正数"))
        elif m and not m["kp"]:
            P.warn.append((f"第 {lb} 题", "没写知识点，知识点统计里归到「没写知识点」"))
    extra = [lb for lb in meta if lb not in labels]
    if extra:
        P.warn.append(("「题目」表", f"{'、'.join(extra)} 在「小题得分」里没有这一列，没算进去"))
    students, absent = [], []
    blank_cells = 0
    for r, row in enumerate(ws.iter_rows(min_row=hr + 1, values_only=True), hr + 1):
        vals = [row[i] if i < len(row) else None for i, _ in items]
        name = _txt(row[name_col]) if name_col is not None and name_col < len(row) else ""
        if not name and all(v is None or _txt(v) == "" for v in vals):
            continue
        name = name or f"第{r}行"
        if any(_txt(v) in ABSENT for v in vals) or all(v is None or _txt(v) == "" for v in vals):
            absent.append(name)
            continue
        sc = []
        for (_, lb), v in zip(items, vals):
            try:
                x = _num(v)
            except ValueError:
                P.bad.append((f"第 {r} 行 第 {lb} 题", f"「{_txt(v)}」不是分数"))
                x = 0.0
            if x is None:
                blank_cells += 1
                x = 0.0
            full = (meta.get(lb) or {}).get("full")
            if x < 0 or (full and full > 0 and x > full + 1e-9):
                P.bad.append((f"第 {r} 行 第 {lb} 题", f"得分 {fmt(x)} 不在 0～{fmt(full or 0)} 之间"))
            sc.append(x)
        st_ = {"name": name, "row": r, "scores": sc}
        if total_col is not None and total_col < len(row):
            try:
                t = _num(row[total_col])
            except ValueError:
                t = None
            if t is not None and abs(t - sum(sc)) > 0.01:
                P.warn.append((f"第 {r} 行", f"表里的总分 {fmt(t)} 和小题加起来的 {fmt(sum(sc))} 不一样，按小题加起来算"))
        students.append(st_)
    if blank_cells:
        P.warn.append(("小题得分", f"有 {blank_cells} 格空着，按 0 分算；要是漏填了，补上再跑"))
    if not students:
        P.bad.append(("小题得分", "没有学生的成绩"))
    names = [s["name"] for s in students] + absent
    same = sorted({x for x in names if names.count(x) > 1})
    if same:
        P.warn.append(("姓名", f"有 {len(same)} 个名字重名，分析里按行分开算"))
        P.same = same
    return labels, meta, students, absent, P

# ---------------------------------------------------------------- 计算


def analyze(labels, meta, students, pass_pct: float, good_pct: float) -> dict:
    full = [meta[lb]["full"] for lb in labels]
    full_total = sum(full)
    n = len(students)
    totals = [sum(s["scores"]) for s in students]
    k = max(1, round(n * 0.27))
    order = sorted(range(n), key=lambda i: (-totals[i], i))
    top, bot = order[:k], order[-k:]
    items = []
    for j, lb in enumerate(labels):
        xs = [s["scores"][j] for s in students]
        mean = sum(xs) / n
        disc = (sum(xs[i] for i in top) / k - sum(xs[i] for i in bot) / k) / full[j] if n >= 2 else float("nan")
        it = {"label": lb, "full": full[j], "kp": meta[lb]["kp"] or ["没写知识点"], "type": meta[lb]["type"],
              "mean": mean, "diff": mean / full[j], "disc": disc,
              "zero": sum(1 for x in xs if x == 0) / n, "fullrate": sum(1 for x in xs if abs(x - full[j]) < 1e-9) / n}
        flags = []
        if it["diff"] < LOW_DIFF:
            flags.append("偏难")
        if n >= 10 and not math.isnan(disc) and disc < LOW_DISC:
            flags.append("区分度低")
        if it["zero"] > HIGH_ZERO:
            flags.append("零分多")
        it["flags"] = flags
        items.append(it)
    kps: dict = defaultdict(lambda: [0.0, 0.0, []])
    for j, it in enumerate(items):
        for kp in it["kp"]:
            kps[kp][0] += sum(s["scores"][j] for s in students)
            kps[kp][1] += it["full"] * n
            kps[kp][2].append(it["label"])
    kp_rows = [{"kp": kp, "rate": v[0] / v[1], "items": v[2]} for kp, v in kps.items()]
    kp_rows.sort(key=lambda r: (r["rate"], r["kp"]))
    bands = {name: 0 for _, name in BANDS}
    per = []
    for s, t in zip(students, totals):
        r = t / full_total
        band = next(name for lo, name in BANDS if r >= lo - 1e-9)
        bands[band] += 1
        mine = defaultdict(lambda: [0.0, 0.0])
        for j, it in enumerate(items):
            for kp in it["kp"]:
                mine[kp][0] += s["scores"][j]
                mine[kp][1] += it["full"]
        weak = sorted(((v[0] / v[1], kp) for kp, v in mine.items() if kp != "没写知识点" and v[0] / v[1] < WEAK))
        per.append({"name": s["name"], "row": s["row"], "total": t, "band": band, "weak": [kp for _, kp in weak[:3]],
                    "wrong": [it["label"] for j, it in enumerate(items) if s["scores"][j] < it["full"] / 2]})
    return {
        "n": n, "full": full_total, "items": items, "kps": kp_rows, "bands": bands, "students": per,
        "mean": sum(totals) / n, "median": st.median(totals), "std": st.pstdev(totals) if n > 1 else 0.0,
        "max": max(totals), "min": min(totals), "pass_pct": pass_pct, "good_pct": good_pct,
        "pass": sum(1 for t in totals if t >= full_total * pass_pct / 100 - 1e-9) / n,
        "good": sum(1 for t in totals if t >= full_total * good_pct / 100 - 1e-9) / n, "k": k,
    }

# ---------------------------------------------------------------- 输出


def write_xlsx(path: Path, A: dict, absent: list[str], P: Problems):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    bold, red = Font(bold=True), PatternFill("solid", fgColor="FDE2E2")
    wb = Workbook()

    def sheet(title, head, rows, widths=None, flag_col=None):
        ws = wb.create_sheet(title)
        ws.append(head)
        for c in ws[1]:
            c.font = bold
        for r in rows:
            ws.append(r)
            if flag_col is not None and r[flag_col]:
                for c in ws[ws.max_row]:
                    c.fill = red
        for i, w in enumerate(widths or [], 1):
            ws.column_dimensions[ws.cell(1, i).column_letter].width = w
        ws.freeze_panes = "A2"
        return ws
    wb.remove(wb.active)
    sheet("总体", ["项目", "数值"], [
        ["参考人数", A["n"]], ["缺考", len(absent)], ["满分", A["full"]], ["平均分", round(A["mean"], 2)],
        ["中位数", round(A["median"], 2)], ["标准差", round(A["std"], 2)], ["最高分", A["max"]], ["最低分", A["min"]],
        [f"及格率（≥{fmt(A['pass_pct'])}%）", pct(A["pass"])], [f"优秀率（≥{fmt(A['good_pct'])}%）", pct(A["good"])]], [24, 14])
    sheet("每题", ["题号", "题型", "知识点", "分值", "平均分", "难度（得分率）", "区分度", "零分率", "满分率", "提醒"],
          [[it["label"], it["type"], "、".join(it["kp"]), it["full"], round(it["mean"], 2), round(it["diff"], 2),
            "" if math.isnan(it["disc"]) else round(it["disc"], 2), pct(it["zero"]), pct(it["fullrate"]), "、".join(it["flags"])]
           for it in A["items"]], [8, 8, 22, 6, 8, 14, 8, 8, 8, 18], flag_col=9)
    sheet("知识点", ["知识点", "得分率", "涉及的题"], [[r["kp"], pct(r["rate"]), "、".join(r["items"])] for r in A["kps"]], [24, 10, 30])
    sheet("分数段", ["分数段（占满分）", "人数", "占比"],
          [[name, A["bands"][name], pct(A["bands"][name] / A["n"])] for _, name in BANDS], [18, 8, 8])
    sheet("学生", ["姓名", "总分", "分数段", "薄弱知识点", "得分不到一半的题"],
          [[s["name"], s["total"], s["band"], "、".join(s["weak"]) or "—", "、".join(s["wrong"]) or "—"] for s in A["students"]],
          [12, 8, 12, 36, 30])
    if absent:
        sheet("缺考", ["姓名"], [[x] for x in absent], [12])
    if P.warn:
        sheet("要看一下的", ["位置", "说明"],
              [[w, m + (f"：{'、'.join(P.same)}" if w == "姓名" and P.same else "")] for w, m in P.warn], [20, 70])
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(path))


def _table(head, rows) -> list[str]:
    out = ["| " + " | ".join(head) + " |", "|" + "---|" * len(head)]
    out += ["| " + " | ".join(str(x).replace("|", "／").replace("\n", " ") for x in r) + " |" for r in rows]
    return out


def write_md(path: Path, A: dict, absent: list[str], P: Problems, codes: dict, src_name: str):
    import zy_life
    out = ["# 试卷分析", "",
           f"本文件由 hw_tool.py 根据 {src_name} 生成，数字都是脚本算的；学生姓名换成了〔学生N〕代号，"
           f"按原表顺序列出，不按分数排序（义务教育阶段不公布考试成绩和排名）。", "",
           "## 总体", "",
           f"- 参考 {A['n']} 人" + (f"，缺考 {len(absent)} 人（{'、'.join(codes[x] for x in absent)}），不算进平均分" if absent else ""),
           f"- 满分 {fmt(A['full'])}；平均分 {fmt(A['mean'])}，中位数 {fmt(A['median'])}，标准差 {fmt(A['std'])}",
           f"- 及格率 {pct(A['pass'])}（≥{fmt(A['pass_pct'])}% 满分），优秀率 {pct(A['good'])}（≥{fmt(A['good_pct'])}% 满分）", "",
           "## 每题", "",
           f"难度 = 平均分 ÷ 分值（越小越难）；区分度 = （总分前 27% 的 {A['k']} 人平均分 − 后 27% 的 {A['k']} 人平均分）÷ 分值。"
           f"提醒：难度 < {LOW_DIFF} 标「偏难」，区分度 < {LOW_DISC} 标「区分度低」（请看看题目本身），零分率 > {HIGH_ZERO:.0%} 标「零分多」。", ""]
    out += _table(["题号", "题型", "知识点", "分值", "平均分", "难度", "区分度", "零分率", "提醒"],
                  [[it["label"], it["type"] or "—", "、".join(it["kp"]), fmt(it["full"]), fmt(it["mean"]), fmt(it["diff"]),
                    "—" if math.isnan(it["disc"]) else fmt(it["disc"]), pct(it["zero"]), "、".join(it["flags"]) or "—"]
                   for it in A["items"]])
    flagged = [it for it in A["items"] if it["flags"]]
    if flagged:
        out += ["", "要重点讲的：" + "；".join(f"第 {it['label']} 题（{'、'.join(it['flags'])}，难度 {fmt(it['diff'])}）" for it in flagged)]
    out += ["", "## 知识点（得分率从低到高）", ""]
    out += _table(["知识点", "得分率", "涉及的题"], [[r["kp"], pct(r["rate"]), "、".join(r["items"])] for r in A["kps"]])
    out += ["", "## 分数段", ""]
    out += _table(["分数段（占满分）", "人数", "占比"], [[name, A["bands"][name], pct(A["bands"][name] / A["n"])] for _, name in BANDS])
    out += ["", "## 每个学生的薄弱知识点（按原表顺序）", "",
            f"薄弱知识点：这名学生在这个知识点上得分不到 {WEAK:.0%}，最多列 3 个。", ""]
    out += _table(["学生", "分数段", "薄弱知识点", "得分不到一半的题"],
                  [[codes[s["name"] + f"#{s['row']}"], s["band"], "、".join(s["weak"]) or "—", "、".join(s["wrong"]) or "—"]
                   for s in A["students"]])
    if P.warn:
        out += ["", "## 要看一下的", ""] + _table(["位置", "说明"], [[w[0], w[1]] for w in P.warn])
    out += ["", "## 下一步", "",
            "按 references/成绩表怎么填.md 的「讲评要点」写 讲评要点.md：先讲哪几题、学生可能卡在哪（依据是上面的得分率，只写「可能」）、"
            "建议的同类练习。只用上面的数字，不写排名、名次。写完运行 zy_life.py check 讲评要点.md --domain edu。", "",
            zy_life.disclaimer("edu"), ""]
    path.write_text("\n".join(out), encoding="utf-8")


def run(a) -> int:
    import zy_life as zl
    src = Path(a.xlsx).expanduser()
    if not src.is_file():
        raise hw.UserError(f"找不到成绩表：{src}")
    if src.suffix.lower() != ".xlsx":
        raise hw.UserError("成绩表要是 .xlsx（Excel 或 WPS 另存为 .xlsx；.xls 和 .csv 先另存）")
    if not (0 < a.pass_ <= 100 and 0 < a.good <= 100 and a.pass_ <= a.good):
        raise hw.UserError("--pass 和 --good 是占满分的百分比，0～100，及格线不能高于优秀线")
    out = Path(a.out).expanduser() if a.out else src.parent
    labels, meta, students, absent, P = read_table(src)
    print(f"成绩表：{len(students)} 人有成绩，缺考 {len(absent)} 人，{len(labels)} 道题")
    for w, m in P.bad:
        print(f"  ✗ {w}　{m}")
    for w, m in P.warn:
        print(f"  ⚠ {w}　{m}" + (f"（{'、'.join(P.rank_cols)}）" if w == "表头" and P.rank_cols and "排序" in m else "")
              + ("，名单见 试卷分析.xlsx 的「要看一下的」表" if w == "姓名" and P.same else ""))
    if P.bad:
        print(f"有 {len(P.bad)} 处 ✗ 要先改成绩表，改完再运行 class；没写分析。")
        return 2
    A = analyze(labels, meta, students, a.pass_, a.good)
    mk = zl.Masker()
    codes = {}
    for s in A["students"]:
        codes[s["name"] + f"#{s['row']}"] = mk.code("学生", s["name"] + f"#{s['row']}")
    for x in absent:
        codes[x] = mk.code("学生", x)
    out.mkdir(parents=True, exist_ok=True)
    write_xlsx(out / OUT_XLSX, A, absent, P)
    write_md(out / OUT_MD, A, absent, P, codes, src.name)
    mp = {c: v.rsplit("#", 1)[0] for v, c in codes.items()}
    mpath = out / MAP_NAME
    old = {}
    if mpath.exists():
        try:
            old = json.loads(mpath.read_text(encoding="utf-8"))
        except ValueError:
            old = {}
    mpath.write_text(json.dumps({**old, **mp}, ensure_ascii=False, indent=1), encoding="utf-8")
    flagged = [it["label"] for it in A["items"] if it["flags"]]
    print(f"平均分 {fmt(A['mean'])} / {fmt(A['full'])}，及格率 {pct(A['pass'])}，优秀率 {pct(A['good'])}"
          + (f"；要重点讲的题：{'、'.join(flagged)}" if flagged else ""))
    print(f"写到 {out}/：{OUT_XLSX}（老师本机看，有真名，不排名）、{OUT_MD}（只有代号，AI 只读这个）")
    return 0
