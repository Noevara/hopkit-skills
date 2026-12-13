"""输出：质性编码表 Excel、主题归纳 Markdown。只有逐字核对一致、编码在手册里、不是待人工确认的片段才计入统计。"""

from __future__ import annotations

import math
import random
import re
import shutil
import time
import unicodedata
from dataclasses import dataclass, field
from pathlib import Path

from qc_check import Codebook
from quote_check import EXACT, canon

XLSX = "质性编码表.xlsx"
SUMMARY = "主题归纳.md"

OK_FILL, BAD_FILL, GRAY_FILL, WARN_FILL = "C6EFCE", "FFC7CE", "D9D9D9", "FFEB9C"
HEAT = ["DDEBF7", "9DC3E6", "5B9BD5"]
SPOT_CHOICES = "同意,编码不准,应换编码,不该编码"
PENDING_CHOICES = "保留暂定编码,换成其他编码,不编码,新增编码"


@dataclass
class Rec:
    src: str          # P01 / 第 12 行
    pos: str          # 第 5 段（问卷为空）
    who: str          # 说话人 / 分组
    quote: str
    full: str         # 整段原文（问卷为空）
    codes: list[str]  # 在编码手册里的编码
    pending: str
    status: str       # 程序核对
    counted: bool
    person: str       # 按人计数用：访谈稿编号 / 问卷行号
    note: str = ""
    order: tuple = ()
    themes: list[str] = field(default_factory=list)

    @property
    def key(self) -> str:
        return f"{self.src}|{self.pos}|{canon(self.quote)[:24]}"


# ---------- 整理数据 ----------

def interview_data(settings: dict, docs: list[dict], units: dict, cb: Codebook, results: dict) -> dict:
    names = set(cb.code_names)
    recs, uncoded, filled, bad = [], [], [], {}
    for di, d in enumerate(docs):
        did = d["编号"]
        r = results.get(did)
        if not r or not r.filled:
            continue
        filled.append(did)
        if r.errors:
            bad[did] = r.errors
        by_no = {u["段"]: u for u in units[did]}
        for sg in r.segs:
            u = by_no.get(sg.found[0], {}) if sg.found else {}
            codes = [c for c in sg.codes if c in names]
            single = len(sg.found) == 1
            ok = sg.status == EXACT and single and u.get("角色") != "访谈者"
            counted = ok and bool(codes) and not sg.pending
            if sg.pending:
                note = "待人工确认，暂不计入"
            elif not ok:
                note = "引文或段号还要改，暂不计入"
            elif not codes:
                note = "编码不在编码手册里，暂不计入"
            else:
                note = ""
            pos = f"第 {sg.found[0]} 段" if sg.found else (f"第 {sg.para} 段" if sg.para not in (None, "") else "")
            recs.append(Rec(did, pos, sg.speaker or u.get("说话人", ""), sg.quote, u.get("文本", ""), codes,
                            sg.pending, sg.status or "未核对", counted, did, note,
                            (di, sg.found[0] if sg.found else 0, sg.idx),
                            _themes(cb, codes)))
        for p in r.uncoded:
            u = by_no[p]
            uncoded.append({"来源": did, "位置": f"第 {p} 段", "说话人": u["说话人"], "文本": u["文本"]})
    return {"模式": "访谈", "人": filled, "记录": recs, "未编码": uncoded, "要改": bad,
            "没编": [d["编号"] for d in docs if d["编号"] not in filled], "分组": [], "总数": len(docs)}


def survey_data(settings: dict, rows: list[dict], cb: Codebook, results: dict) -> dict:
    names = set(cb.code_names)
    rc_of, bad = {}, {}
    for bid, r in results.items():
        rc_of.update(r.rows)
        if r.errors:
            bad[bid] = r.errors
    recs, people = [], []
    for i, x in enumerate(rows):
        base = x.get("同", x["行"])
        rc = rc_of.get(base)
        grp = x.get("分组", "")
        src = f"第 {x['行']} 行"
        dup = f"与第 {base} 行相同，编码跟着它" if "同" in x else ""
        if rc is None:
            recs.append(Rec(src, "", grp, x["文本"], "", [], "", "未编码", False, str(x["行"]),
                            "；".join(t for t in ("还没编码", dup) if t), (i,)))
            continue
        codes = [c for c in rc.codes if c in names]
        counted = not rc.invalid and not rc.pending and bool(codes)
        note = "无效回答" if rc.invalid else "待人工确认，暂不计入" if rc.pending else "" if codes else "编码不在编码手册里，暂不计入"
        recs.append(Rec(src, "", grp, x["文本"], "", codes, rc.pending, "无效回答" if rc.invalid else "已编码",
                        counted, str(x["行"]), "；".join(t for t in (note, dup) if t), (i,), _themes(cb, codes)))
        if counted:
            people.append(str(x["行"]))
    groups = sorted({x.get("分组", "") for x in rows if x.get("分组", "")}, key=_gkey)
    return {"模式": "问卷", "人": people, "记录": recs, "未编码": [], "要改": bad, "没编": [],
            "分组": groups, "总数": len(rows),
            "无效": sum(1 for r in recs if r.status == "无效回答"),
            "待编": sum(1 for r in recs if r.status == "未编码")}


_CN_NUM = str.maketrans("一二三四五六七八九", "123456789")
_STAGE = ("本", "硕", "研", "博")


def _gkey(g: str):
    """研一 研二 研三 博一 … 按学段和年级排，其余按数字顺序。"""
    s = str(g).translate(_CN_NUM)
    stage = next((i for i, k in enumerate(_STAGE) if s.startswith(k)), len(_STAGE))
    nums = [int(x) for x in re.findall(r"\d+", s)]
    return (stage, nums, s)


def _themes(cb: Codebook, codes: list[str]) -> list[str]:
    out = []
    for c in codes:
        t = cb.theme_of(c)
        if t and t not in out:
            out.append(t)
    return out


def _units(cb: Codebook) -> tuple[str, list[str]]:
    """归纳了主题就按主题统计，还没归纳就按编码统计。"""
    return ("主题", cb.theme_names) if cb.themes else ("编码", cb.code_names)


def _members(rec: Rec, kind: str) -> list[str]:
    return rec.themes if kind == "主题" else rec.codes


def stats(data: dict, cb: Codebook) -> dict:
    counted = [r for r in data["记录"] if r.counted]
    out = {}
    for kind, names in (("编码", cb.code_names), ("主题", cb.theme_names)):
        for n in names:
            rs = [r for r in counted if n in _members(r, kind)]
            out[(kind, n)] = {"片段": len(rs), "人": sorted({r.person for r in rs}, key=_pkey), "记录": rs}
    return out


def _pkey(p: str):
    m = re.match(r"([^\d]*)(\d+)", p)
    return (m.group(1), int(m.group(2))) if m else (p, 0)


def is_low(n: int, total: int, mode: str) -> bool:
    if not total or not n:
        return False
    if mode == "访谈":
        return n <= max(2, total // 4)
    return n / total < 0.05


def examples(recs: list[Rec], k: int = 3, ideal: int = 40) -> list[Rec]:
    """代表性原话：每人最多一句，优先长度适中的。"""
    pool = sorted(recs, key=lambda r: (abs(len(canon(r.quote)) - ideal), r.order))
    out, seen = [], set()
    for r in pool:
        if r.person in seen:
            continue
        out.append(r)
        seen.add(r.person)
        if len(out) >= k:
            break
    return sorted(out, key=lambda r: r.order)


def cite(r: Rec) -> str:
    return f"{r.src} {r.pos}".strip()


def spot_sample(data: dict, seed: str, keep: list[str]) -> list[str]:
    """随机抽查：访谈 10%（10–40 处），问卷 5%（20–60 条）。已抽过的保留，不够再补。"""
    pool = [r for r in data["记录"] if r.counted and "相同" not in r.note]
    keys = [r.key for r in pool]
    if data["模式"] == "访谈":
        n = min(len(keys), max(10, min(40, math.ceil(len(keys) * 0.1))))
    else:
        n = min(len(keys), max(20, min(60, math.ceil(len(keys) * 0.05))))
    chosen = [k for k in keep if k in keys][:n]
    rest = [k for k in keys if k not in chosen]
    random.Random(seed).shuffle(rest)
    chosen += rest[:n - len(chosen)]
    order = {k: i for i, k in enumerate(keys)}
    return sorted(set(chosen), key=lambda k: order[k])


# ---------- Excel ----------

def _lines(s: str, col_width: float) -> int:
    n = 0
    for line in str(s).split("\n"):
        w = sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in line)
        n += max(1, math.ceil(w / max(8, col_width)))
    return n


def _fit(ws, row: int, pairs: list[tuple[str, float]], lo: float = 18):
    h = max(_lines(s, w) for s, w in pairs) * 15.5 + 4
    ws.row_dimensions[row].height = min(409, max(lo, h))


def write_excel(out: Path, settings: dict, cb: Codebook, data: dict, spot: list[str]) -> Path:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.datavalidation import DataValidation

    path = out / XLSX
    manual = {}
    if path.exists():
        manual = _read_manual(path)
        bak = out / ".cache" / "旧版"
        bak.mkdir(parents=True, exist_ok=True)
        shutil.copy2(path, bak / f"质性编码表_{time.strftime('%Y%m%d_%H%M%S')}.xlsx")

    mode = data["模式"]
    iv = mode == "访谈"
    st = stats(data, cb)
    kind, units = _units(cb)
    total = len(data["人"])
    wb = Workbook()
    head_font = Font(bold=True, color="FFFFFF")
    head_fill = PatternFill("solid", fgColor="1B5C95")
    wrap = Alignment(wrap_text=True, vertical="top")
    center = Alignment(horizontal="center", vertical="center")
    fill = lambda c: PatternFill("solid", fgColor=c)  # noqa: E731

    def header(ws, heads, widths):
        ws.append(heads)
        for c in ws[1]:
            c.font, c.fill = head_font, head_fill
            c.alignment = Alignment(vertical="center", wrap_text=True)
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w
        ws.row_dimensions[1].height = 30
        ws.page_setup.orientation = "landscape"
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.print_title_rows = "1:1"

    def put(ws, vals, widths, fit_cols):
        ws.append(vals)
        row = ws.max_row
        for c in ws[row]:
            c.alignment = wrap
        _fit(ws, row, [(str(vals[i] or ""), widths[i]) for i in fit_cols])
        return row

    def mk(sheet, key):
        return manual.get(sheet, {}).get(key, {})

    # ---------- 编码表 ----------
    ws = wb.active
    ws.title = "编码表"
    if iv:
        heads = ["受访者", "段", "说话人", "原文", "编码", "主题", "待人工确认", "程序核对", "说明", "我的批注"]
        widths = [8, 8, 10, 60, 22, 18, 26, 10, 22, 24]
    else:
        heads = ["行号", "分组", "回答", "编码", "主题", "待人工确认", "程序核对", "说明", "我的批注"]
        widths = [9, 10, 60, 24, 18, 26, 10, 26, 24]
    header(ws, heads, widths)
    for r in sorted(data["记录"], key=lambda r: r.order):
        m = mk("编码表", r.key)
        base = [r.src, r.pos, r.who] if iv else [r.src, r.who]
        vals = base + [r.quote, "、".join(r.codes), "、".join(r.themes), r.pending, r.status, r.note, m.get("我的批注", "")]
        row = put(ws, vals, widths, [len(base), len(base) + 5])
        sc = ws.cell(row, len(base) + 5)
        sc.fill = fill(OK_FILL if r.counted else GRAY_FILL if r.status in ("无效回答", "未编码") else
                       WARN_FILL if r.pending else BAD_FILL)
    ws.freeze_panes = "D2" if iv else "C2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(heads))}{ws.max_row}"

    # ---------- 编码手册 ----------
    ws2 = wb.create_sheet("编码手册")
    unit_word = "片段数" if iv else "回答数"
    heads2 = ["主题", "编码", "定义", "纳入", "排除", unit_word, "人数" if iv else "占有效回答", "示例原文"]
    widths2 = [14, 16, 36, 26, 26, 8, 10, 56]
    header(ws2, heads2, widths2)
    order = {t: i for i, t in enumerate(cb.theme_names)}
    for c in sorted(cb.codes, key=lambda c: (order.get(c["主题"], 99), cb.code_names.index(c["编码"]))):
        s = st[("编码", c["编码"])]
        ex = "\n".join(f"「{x.quote}」（{cite(x)}）" for x in examples(s["记录"], 2, 30))
        n = len(s["人"])
        share = f"{n}（{n / total:.0%}）" if not iv and total else n
        put(ws2, [c["主题"], c["编码"], c["定义"], c["纳入"], c["排除"], s["片段"], share, ex],
            widths2, [2, 3, 4, 7])
    ws2.freeze_panes = "C2"

    # ---------- 主题归纳 ----------
    ws3 = wb.create_sheet(f"{kind}归纳")
    who_word = "涉及受访者" if iv else "分组分布"
    heads3 = [kind, "说明", "包含编码", "人数", "占比", unit_word, who_word, "代表性原话", "备注"]
    widths3 = [16, 30, 22, 7, 8, 8, 22, 64, 18]
    header(ws3, heads3, widths3)
    for n in units:
        s = st[(kind, n)]
        k = len(s["人"])
        if kind == "主题":
            desc = next(t["说明"] for t in cb.themes if t["主题"] == n)
            inc = "、".join(c["编码"] for c in cb.codes if c["主题"] == n)
        else:
            desc, inc = cb.code(n).get("定义", ""), n
        if iv:
            who = "、".join(s["人"])
        else:
            who = "；".join(f"{g} {sum(1 for r in s['记录'] if r.who == g)}" for g in data["分组"]) if data["分组"] else ""
        ex = "\n".join(f"「{x.quote}」（{cite(x)}）" for x in examples(s["记录"], 3, 40 if iv else 25))
        low = is_low(k, total, mode)
        row = put(ws3, [n, desc, inc, k, f"{k / total:.0%}" if total else "", s["片段"], who, ex,
                        "低频：出现少，不等于不重要，请回原文看" if low else ""], widths3, [1, 2, 6, 7])
        if low:
            ws3.cell(row, 9).fill = fill(WARN_FILL)
        ws3.cell(row, 1).font = Font(bold=True)
    ws3.freeze_panes = "B2"

    # ---------- 交叉表 ----------
    if iv and units:
        ws4 = wb.create_sheet(f"受访者×{kind}")
        heads4 = ["受访者"] + units + ["合计"]
        header(ws4, heads4, [9] + [max(8, min(16, len(u) * 2 + 2)) for u in units] + [7])
        for did in data["人"]:
            cnt = [sum(1 for r in st[(kind, u)]["记录"] if r.person == did) for u in units]
            ws4.append([did] + [x or "" for x in cnt] + [sum(1 for x in cnt if x)])
            row = ws4.max_row
            for j, x in enumerate(cnt, 2):
                c = ws4.cell(row, j)
                c.alignment = center
                if x:
                    c.fill = fill(HEAT[min(x, 3) - 1])
            ws4.cell(row, len(units) + 2).alignment = center
        ws4.append(["人数"] + [len(st[(kind, u)]["人"]) for u in units] + [""])
        for c in ws4[ws4.max_row]:
            c.font = Font(bold=True)
            c.alignment = center
        ws4.append([])
        ws4.append([f"格子里的数字是这位受访者在这个{kind}下被编码的片段数；颜色越深片段越多。「人数」是提到这个{kind}的受访者人数。"])
        ws4.freeze_panes = "B2"
    elif not iv and data["分组"] and units:
        ws4 = wb.create_sheet(f"{kind}×分组")
        gcol = settings.get("问卷", {}).get("分组列", "分组")
        heads4 = [kind] + [f"{g}" for g in data["分组"]] + ["合计"]
        header(ws4, heads4, [16] + [12] * len(data["分组"]) + [12])
        base = {g: sum(1 for r in data["记录"] if r.counted and r.who == g) for g in data["分组"]}
        ws4.append([f"有效回答数（{gcol}）"] + [base[g] for g in data["分组"]] + [total])
        for c in ws4[ws4.max_row]:
            c.font = Font(bold=True)
        for u in units:
            rs = st[(kind, u)]["记录"]
            vals = [u]
            for g in data["分组"]:
                k = len({r.person for r in rs if r.who == g})
                vals.append(f"{k}（{k / base[g]:.0%}）" if base[g] else "0")
            k = len(st[(kind, u)]["人"])
            vals.append(f"{k}（{k / total:.0%}）" if total else "0")
            ws4.append(vals)
            for c in ws4[ws4.max_row][1:]:
                c.alignment = center
        ws4.append([])
        ws4.append([f"格子里是提到这个{kind}的人数，括号里是占该组有效回答的比例。一条回答可以同时属于几个{kind}，所以比例加起来会超过 100%。"])
        ws4.freeze_panes = "B2"

    # ---------- 待人工确认 ----------
    ws5 = wb.create_sheet("待人工确认")
    pend = [r for r in sorted(data["记录"], key=lambda r: r.order) if r.pending]
    if iv:
        heads5 = ["受访者", "段", "原文", "整段原文", "拿不准的原因", "暂定编码", "我的判断", "判断说明"]
        widths5 = [8, 8, 40, 50, 36, 18, 16, 26]
    else:
        heads5 = ["行号", "分组", "回答", "拿不准的原因", "暂定编码", "我的判断", "判断说明"]
        widths5 = [9, 10, 50, 40, 18, 16, 26]
    header(ws5, heads5, widths5)
    for r in pend:
        m = mk("待人工确认", r.key)
        base = [r.src, r.pos, r.quote, r.full] if iv else [r.src, r.who, r.quote]
        put(ws5, base + [r.pending, "、".join(r.codes), m.get("我的判断", ""), m.get("判断说明", "")],
            widths5, [2, 3, 4] if iv else [2, 3])
    _validation(ws5, DataValidation, "G" if iv else "F", PENDING_CHOICES)

    # ---------- 抽查 ----------
    ws6 = wb.create_sheet("抽查")
    by_key = {r.key: r for r in data["记录"]}
    if iv:
        heads6 = ["序号", "受访者", "段", "原文", "编码", "编码定义", "整段原文", "抽查结果", "抽查备注"]
        widths6 = [6, 8, 8, 40, 16, 32, 50, 12, 24]
    else:
        heads6 = ["序号", "行号", "回答", "编码", "编码定义", "抽查结果", "抽查备注"]
        widths6 = [6, 9, 50, 18, 40, 12, 24]
    header(ws6, heads6, widths6)
    for i, k in enumerate(spot, 1):
        r = by_key.get(k)
        if not r:
            continue
        m = mk("抽查", k)
        defs = "\n".join(f"{c}：{cb.code(c).get('定义', '')}" for c in r.codes)
        base = [i, r.src, r.pos, r.quote, "、".join(r.codes), defs, r.full] if iv else \
            [i, r.src, r.quote, "、".join(r.codes), defs]
        put(ws6, base + [m.get("抽查结果", ""), m.get("抽查备注", "")], widths6,
            [3, 5, 6] if iv else [2, 4])
    _validation(ws6, DataValidation, "H" if iv else "F", SPOT_CHOICES)
    ws6.freeze_panes = "D2" if iv else "C2"

    # ---------- 未编码的受访者发言 ----------
    if iv and data["未编码"]:
        ws7 = wb.create_sheet("未编码的发言")
        header(ws7, ["受访者", "段", "说话人", "内容"], [8, 8, 10, 100])
        for u in data["未编码"]:
            put(ws7, [u["来源"], u["位置"], u["说话人"], u["文本"]], [8, 8, 10, 100], [3])

    # ---------- 说明 ----------
    ws8 = wb.create_sheet("说明")
    ws8.column_dimensions["A"].width = 110
    rq = settings.get("研究问题") or cb.question
    lines = [("质性编码表 · 使用说明", True),
             (f"研究问题：{rq or '（未填写）'}", False),
             (f"材料：{settings.get('来源', '')}", False),
             (f"生成时间：{time.strftime('%Y-%m-%d %H:%M')}", False),
             ("", False),
             ("各张表", True),
             ("「编码表」：每一条编码一行。「原文」都由程序逐字核对过，确实出现在标注的那一段（问卷为那一行）。"
              "「程序核对」绿色的计入统计；黄色是待人工确认，暂不计入；红色是还有要改的地方；灰色是无效回答或还没编码。" if iv else
              "「编码表」：问卷每一行一条。和前面完全相同的回答，编码跟着第一次出现的那一行。"
              "「程序核对」绿色的计入统计；黄色是待人工确认，暂不计入；灰色是无效回答或还没编码。", False),
             ("「编码手册」：每个编码的定义、纳入和排除标准，以及它出现的次数和示例原文。别人照着这份手册编码，应该能得到差不多的结果。", False),
             (f"「{kind}归纳」：每个{kind}有多少{'位受访者' if iv else '人'}提到、代表性原话。代表性原话尽量取自不同的人。", False),
             (f"「受访者×{kind}」：谁提到了哪些{kind}，可以看出{kind}在受访者之间的分布。" if iv else
              f"「{kind}×分组」：各组提到每个{kind}的人数和比例。", False),
             ("「待人工确认」：编码时拿不准的片段，写了拿不准的原因。请你逐条判断，在「我的判断」里选，必要时修改编码文件后重新生成。", False),
             ("「抽查」：随机抽出的一部分编码（访谈约 10%，问卷约 5%）。请对照原文看编码是否贴切，在「抽查结果」里选：同意 / 编码不准 / 应换编码 / 不该编码。" if iv else
              "「抽查」：随机抽出的一部分回答（约 5%）。请看编码是否贴切，在「抽查结果」里选：同意 / 编码不准 / 应换编码 / 不该编码。", False),
             ("「未编码的发言」：受访者说了但没有编码的段落，请扫一眼，确认确实与研究问题无关。" if iv else "", False),
             ("", False),
             ("怎么看这些数字", True),
             (f"统计按人计数：同一位{'受访者' if iv else '答题人'}在一个{kind}下说了几次，只算 1 人。"
              + ("" if iv else "占比的分母是有效回答数（去掉无效回答和待人工确认的）。"), False),
             ("质性研究里，人数多少只说明「有多少人提到」，不代表重要程度。只有一两个人提到的低频主题，可能正是值得深挖的发现，已在「备注」里标出。", False),
             ("编码和主题是 AI 按你的研究问题起草的，程序能保证原文一字不差、编码都在手册里，但不能保证编码贴切、主题归纳合理。"
              "请务必完成「抽查」和「待人工确认」两张表，主题的命名和取舍由你决定。", False),
             ("", False),
             ("重新生成这张表时，「我的批注」「我的判断」「判断说明」「抽查结果」「抽查备注」里你填的内容会保留，旧表备份在结果目录的 .cache/旧版 里。", False)]
    for text, bold in lines:
        if not text and not bold and ws8.max_row > 1 and ws8.cell(ws8.max_row, 1).value in (None, ""):
            continue
        ws8.append([text])
        c = ws8.cell(ws8.max_row, 1)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        if bold:
            c.font = Font(bold=True, size=12 if text.startswith("质性编码表") else 11)
    wb.move_sheet("说明", offset=-(len(wb.sheetnames) - 1))
    wb.active = 1
    wb.save(path)
    return path


def _validation(ws, DataValidation, col: str, choices: str):
    if ws.max_row < 2:
        return
    dv = DataValidation(type="list", formula1=f'"{choices}"', allow_blank=True)
    dv.error = "请从下拉框里选"
    ws.add_data_validation(dv)
    dv.add(f"{col}2:{col}{ws.max_row}")


MANUAL = {"编码表": ["我的批注"], "待人工确认": ["我的判断", "判断说明"], "抽查": ["抽查结果", "抽查备注"]}


def _read_manual(path: Path) -> dict:
    from openpyxl import load_workbook

    out = {}
    try:
        wb = load_workbook(path, read_only=True)
    except Exception:
        return out
    try:
        for sheet, cols in MANUAL.items():
            if sheet not in wb.sheetnames:
                continue
            rows = list(wb[sheet].iter_rows(values_only=True))
            if not rows:
                continue
            h = [str(x or "") for x in rows[0]]
            iv = "受访者" in h
            src_col = "受访者" if iv else "行号"
            text_col = "原文" if iv else "回答"
            m = {}
            for r in rows[1:]:
                d = dict(zip(h, r))
                if not d.get(src_col):
                    continue
                vals = {k: d.get(k) or "" for k in cols}
                if not any(vals.values()):
                    continue
                pos = (d.get("段") or "") if iv else ""
                key = f"{d[src_col]}|{pos}|{canon(str(d.get(text_col) or ''))[:24]}"
                m[key] = vals
            out[sheet] = m
    finally:
        wb.close()
    return out


# ---------- Markdown ----------

def summary_md(settings: dict, cb: Codebook, data: dict, spot: list[str]) -> str:
    iv = data["模式"] == "访谈"
    st = stats(data, cb)
    kind, units = _units(cb)
    total = len(data["人"])
    recs = data["记录"]
    counted = [r for r in recs if r.counted]
    pend = [r for r in recs if r.pending]
    blocked = [r for r in recs if not r.counted and not r.pending and r.status not in ("无效回答", "未编码")]
    rq = settings.get("研究问题") or cb.question
    out = [f"# {kind}归纳", "", f"- 研究问题：{rq or '（未填写）'}"]
    if iv:
        out.append(f"- 材料：访谈稿 {data['总数']} 份，已编码 {total} 份" +
                   (f"（还没编：{'、'.join(data['没编'])}）" if data["没编"] else ""))
        out.append(f"- 编码片段：{len(recs)} 个，计入统计 {len(counted)} 个"
                   + (f"，待人工确认 {len(pend)} 个" if pend else "")
                   + (f"，还有要改的 {len(blocked)} 个" if blocked else ""))
    else:
        out.append(f"- 回答：{data['总数']} 条，有效回答 {total} 条"
                   + (f"，无效回答 {data['无效']} 条" if data["无效"] else "")
                   + (f"，待人工确认 {len(pend)} 条" if pend else "")
                   + (f"，还没编码 {data['待编']} 条" if data["待编"] else ""))
    out.append(f"- 编码手册：{len(cb.codes)} 个编码" + (f"，归纳为 {len(cb.themes)} 个主题" if cb.themes else "，还没归纳主题"))
    out.append("")
    if data["要改"]:
        out += ["## 还有要改的地方", "", f"这些{'片段' if iv else '回答'}暂时没有计入统计，按提示改好编码文件后重新生成：", ""]
        for k, errs in data["要改"].items():
            out.append(f"- **{k}**：")
            out += [f"  - {e}" for e in errs[:8]]
            if len(errs) > 8:
                out.append(f"  - ……另有 {len(errs) - 8} 处，运行 check 查看全部")
        out.append("")
    if not units:
        return "\n".join(out)
    rank = sorted(units, key=lambda u: -len(st[(kind, u)]["人"]))
    out += [f"## {kind}一览", "", f"| {kind} | 人数 | 占比 | {'片段' if iv else '回答'} | {'涉及受访者' if iv else '说明'} |",
            "|---|---|---|---|---|"]
    for u in rank:
        s = st[(kind, u)]
        k = len(s["人"])
        tail = "、".join(s["人"]) if iv else (next((t["说明"] for t in cb.themes if t["主题"] == u), "") if kind == "主题" else cb.code(u).get("定义", ""))
        flag = "（低频）" if is_low(k, total, data["模式"]) else ""
        out.append(f"| {u}{flag} | {k} | {k / total:.0%} | {s['片段']} | {tail} |" if total else f"| {u} | 0 | | 0 | |")
    out.append("")
    if kind == "主题":
        out += ["## 编码一览", "", f"| 主题 | 编码 | 人数 | {'片段' if iv else '回答'} |", "|---|---|---|---|"]
        for t in rank:
            for c in sorted((c for c in cb.codes if c["主题"] == t), key=lambda c: -len(st[("编码", c["编码"])]["人"])):
                s = st[("编码", c["编码"])]
                out.append(f"| {t} | {c['编码']} | {len(s['人'])} | {s['片段']} |")
        out.append("")
    out += [f"## 各{kind}的代表性原话", ""]
    for u in rank:
        s = st[(kind, u)]
        out.append(f"### {u}（{len(s['人'])} 人）")
        if kind == "主题":
            t = next(t for t in cb.themes if t["主题"] == u)
            if t["说明"]:
                out.append(f"{t['说明']}")
            out.append(f"包含编码：{'、'.join(c['编码'] for c in cb.codes if c['主题'] == u)}")
        out.append("")
        for x in examples(s["记录"], 3, 40 if iv else 25):
            out.append(f"> 「{x.quote}」（{cite(x)}）")
            out.append("")
    low = [u for u in rank if is_low(len(st[(kind, u)]["人"]), total, data["模式"])]
    if low:
        out += ["## 低频主题" if kind == "主题" else "## 低频编码", "",
                f"{'、'.join(low)} 提到的人少。质性研究里出现少不等于不重要，可能是个别人的特殊经历，也可能是值得深挖的线索，"
                "建议回原文读一读上下文，再决定是单独讨论、并入其他主题，还是在论文里作为补充发现。", ""]
    if data["模式"] == "问卷" and data["分组"] and units:
        out += [f"## 分组差异", "", f"各组比例见质性编码表的「{kind}×分组」。比例相差较大的{kind}值得留意，但开放题样本不是随机抽的，"
                "分组比例只能描述现象，不能直接下「某组更…」的结论。", ""]
    if pend:
        out += ["## 待人工确认", "", f"共 {len(pend)} {'处' if iv else '条'}，暂不计入统计。请在质性编码表的「待人工确认」里逐条判断：", ""]
        for r in pend[:20]:
            out.append(f"- {cite(r)}：「{r.quote[:60]}{'…' if len(r.quote) > 60 else ''}」——{r.pending}")
        if len(pend) > 20:
            out.append(f"- ……另有 {len(pend) - 20} 条，见 Excel")
        out.append("")
    out += ["## 请人工抽查", "",
            f"已随机抽出 {len(spot)} {'处编码' if iv else '条回答'}，在质性编码表的「抽查」里对照原文判断编码是否贴切。"
            "抽查中「编码不准」「应换编码」较多时，说明编码手册的定义还不够清楚，先改定义再重编。", ""]
    if iv and data["未编码"]:
        out += ["## 没有编码的受访者发言", "",
                f"共 {len(data['未编码'])} 段，列在「未编码的发言」里。请扫一眼，确认确实与研究问题无关。", ""]
    out += ["---", "",
            "编码和主题是 AI 按你的研究问题起草的。程序保证引文与原文一字不差、编码都在编码手册里；"
            "编码是否贴切、主题怎么命名和取舍，需要你通过抽查和待人工确认来把关。", ""]
    return "\n".join(out)
