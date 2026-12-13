"""高考志愿：用用户自己查来的往年录取位次，按考生位次分冲、稳、保，排出志愿表（Excel），检查梯度、顺序、保底和服从调剂。
数据全部由用户提供（省考试院、院校招生网、志愿填报指南书），本脚本不带、也不编任何院校的录取数据。"""
from __future__ import annotations

import argparse
import csv
import io
import math
import platform
import re
import sys

import hk_route as hk

# 位次比 q = 院校参考位次 / 考生位次：q < 1 表示院校往年要的位次比考生靠前（更难）
BANDS = {"冲": (0.80, 1.00), "稳": (1.00, 1.20), "保": (1.20, 1.60)}
RATIO = (2, 4, 4)  # 默认冲:稳:保
MISS = {"", "-", "—", "/", "无", "na", "n/a", "none", "null", "#n/a"}


def is_miss(v):
    return v is None or (isinstance(v, str) and v.strip().lower() in MISS)


def to_num(v):
    if is_miss(v):
        return None
    if isinstance(v, (int, float)):
        return None if isinstance(v, float) and math.isnan(v) else float(v)
    s = str(v).strip().replace(",", "").replace("，", "")
    m = re.fullmatch(r"(-?\d+(?:\.\d+)?)\s*(?:名|分|人)?", s)
    return float(m.group(1)) if m else None


def cell(v):
    if is_miss(v):
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def read_rows(path, sheet=None):
    f = hk.need_file(path, ".xlsx", ".xlsm", ".csv", ".txt", ".tsv", ".xls")
    ext = f.suffix.lower()
    if ext == ".xls":
        raise hk.UserError("老版 .xls 请用 Excel 或 WPS 另存为 .xlsx 再来")
    if ext in (".xlsx", ".xlsm"):
        from openpyxl import load_workbook
        wb = load_workbook(f, read_only=True, data_only=True)
        if sheet and sheet not in wb.sheetnames:
            raise hk.UserError(f"没有工作表「{sheet}」，有：{'、'.join(wb.sheetnames)}")
        ws = wb[sheet] if sheet else wb.worksheets[0]
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
    else:
        raw = f.read_bytes()
        text = None
        for enc in ("utf-8-sig", "gb18030"):
            try:
                text = raw.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        if text is None:
            raise hk.UserError("文件编码认不出，请另存为 UTF-8 的 CSV 或 xlsx")
        dialect = "excel-tab" if ext == ".tsv" or text[:2000].count("\t") > text[:2000].count(",") else "excel"
        rows = [list(r) for r in csv.reader(io.StringIO(text), dialect)]
    rows = [r for r in rows if any(not is_miss(v) for v in r)]
    if len(rows) < 2:
        raise hk.UserError(f"{f.name} 里没有数据：第一行写列名，下面每行一条")
    # 表头可能不在第一行（上面有标题），找第一个有两格以上像列名的行
    hi = 0
    for i, r in enumerate(rows[:10]):
        if sum(bool(re.search(r"院校|学校|大学|分数|位次|名次|专业|人数", cell(v))) for v in r) >= 2:
            hi = i
            break
    head = [cell(v) for v in rows[hi]]
    return f, head, rows[hi + 1:]


def find_col(head, *pats, need=False, what=""):
    for p in pats:
        for i, h in enumerate(head):
            if re.search(p, h):
                return i
    if need:
        raise hk.UserError(f"没找到「{what}」这一列。表头现在是：{'、'.join(h for h in head if h)}\n可以先跑 template 生成模板，照着填")
    return None


# ---------- 读往年录取数据 ----------

class School:
    __slots__ = ("name", "major", "years", "plan", "subj", "city", "note", "kind", "ref", "spread", "q", "band", "prob", "tips", "row")

    def __init__(self):
        self.years, self.tips = {}, []


def load_schools(path, sheet=None):
    f, head, rows = read_rows(path, sheet)
    ci = find_col(head, r"院校|学校|大学", need=True, what="院校")
    cm = find_col(head, r"专业组|专业|代码")
    cp = find_col(head, r"计划|招生人数|招生数")
    cs = find_col(head, r"选科|科目要求|再选|首选")
    cc = find_col(head, r"城市|地区|所在地|省份")
    cn = find_col(head, r"备注|说明|层次|类型|标签")
    # 宽表：2025位次、2024最低位次……；长表：一列「年份」+ 一列「最低位次」
    wide = {}
    for i, h in enumerate(head):
        m = re.search(r"(20\d\d)", h)
        if m and re.search(r"位次|名次|排名", h):
            wide.setdefault(int(m.group(1)), {})["rank"] = i
        elif m and re.search(r"分", h):
            wide.setdefault(int(m.group(1)), {})["score"] = i
    cy = find_col(head, r"^年份$|^年度$|年份")
    cr = find_col(head, r"位次|名次|排名")
    csc = find_col(head, r"最低分|分数|投档线")
    if not any("rank" in v for v in wide.values()) and (cy is None or cr is None):
        raise hk.UserError("没找到往年的录取位次。两种写法都行：\n"
                           "  一行一个专业（组），每年一列：2025最低位次、2024最低位次、2023最低位次\n"
                           "  一行一年：院校、专业、年份、最低位次\n"
                           "只有分数没有位次的，先用 rank 命令拿当年的一分一段表把分数换成位次。")
    out, key = [], {}
    for r in rows:
        r = list(r) + [None] * (len(head) - len(r))
        name = cell(r[ci])
        if not name or re.search(r"示例|删掉这行", name):
            continue
        major = cell(r[cm]) if cm is not None else ""
        k = (name, major)
        if k in key:
            s = key[k]
        else:
            s = School()
            s.name, s.major = name, major
            s.plan = to_num(r[cp]) if cp is not None else None
            s.subj = cell(r[cs]) if cs is not None else ""
            s.city = cell(r[cc]) if cc is not None else ""
            s.note = cell(r[cn]) if cn is not None else ""
            s.row = r
            key[k] = s
            out.append(s)
        if wide:
            for y, d in wide.items():
                rk = to_num(r[d["rank"]]) if "rank" in d else None
                sc = to_num(r[d["score"]]) if "score" in d else None
                if rk:
                    s.years[y] = (rk, sc)
        else:
            y, rk = to_num(r[cy]), to_num(r[cr])
            sc = to_num(r[csc]) if csc is not None and csc != cr else None
            if y and rk:
                s.years[int(y)] = (rk, sc)
    if not out:
        raise hk.UserError(f"{f.name} 里没有读到院校（示例行会跳过），先把往年录取数据填进去")
    return f, head, out


def ref_rank(years):
    """参考位次：近三年加权（新的权重大 3:2:1），在对数上算；同时给出波动（对数标准差）"""
    ys = sorted(years, reverse=True)[:3]
    if not ys:
        return None, None
    w = [3, 2, 1][:len(ys)]
    lg = [math.log(years[y][0]) for y in ys]
    m = sum(a * b for a, b in zip(w, lg)) / sum(w)
    sd = (sum((x - sum(lg) / len(lg)) ** 2 for x in lg) / (len(lg) - 1)) ** 0.5 if len(lg) > 1 else None
    return math.exp(m), sd


def prob(q, sd):
    """粗估录取把握：假设院校今年的最低位次在对数上围绕参考位次波动（波动至少 0.15，即一成半左右），
    考生位次比它靠前（数字更小）的概率。只是参考，取到 5% 的整数倍。"""
    s = max(0.15, sd or 0.2)
    z = math.log(q) / s
    p = 0.5 * (1 + math.erf(z / math.sqrt(2)))
    return max(5, min(95, int(round(p * 20)) * 5))


def ptxt(p):
    return "" if p is None else "95% 以上" if p >= 95 else "5% 以下" if p <= 5 else f"约 {p}%"


def subj_ok(req, mine):
    """选科要求是否满足：mine 是考生的选科集合；req 像「物理+化学」「物理/历史」「不限」"""
    if not req or not mine or re.search(r"不限|无要求", req):
        return True
    names = ["物理", "化学", "生物", "历史", "地理", "政治", "技术"]
    if "或" in req or "/" in req or "／" in req:
        return any(n in req and n in mine for n in names)
    return all(n in mine for n in names if n in req)


def classify(schools, rank, bands=BANDS):
    for s in schools:
        s.ref, s.spread = ref_rank(s.years)
        s.tips = []
        if s.ref is None:
            s.q, s.band, s.prob = None, "缺数据", None
            s.tips.append("没有往年位次，没法判断")
            continue
        s.q = s.ref / rank
        s.prob = prob(s.q, s.spread)
        s.band = "难度大"
        for b, (lo, hi) in bands.items():
            if lo <= s.q < hi:
                s.band = b
        if s.q >= bands["保"][1]:
            s.band = "过保"
        ys = sorted(s.years)
        if len(ys) == 1:
            s.tips.append("只有一年数据，波动看不出来")
        if s.spread and s.spread > 0.25:
            s.tips.append("各年位次波动大")
        if len(ys) >= 2:
            a, b = s.years[ys[-2]][0], s.years[ys[-1]][0]
            if b < a * 0.85:
                s.tips.append(f"{ys[-1]} 年位次明显上升（变难），今年可能继续热")
            elif b > a * 1.2:
                s.tips.append(f"{ys[-1]} 年位次明显下降（变容易），今年可能「大小年」反弹")
        if s.plan is not None and s.plan <= 3:
            s.tips.append(f"只招 {s.plan:g} 人，录取线容易跳")


def pick_even(items, k):
    """从按难度排好的候选里均匀挑 k 个（拉开梯度）"""
    if k <= 0:
        return []
    if len(items) <= k:
        return list(items)
    if k == 1:
        return [items[len(items) // 2]]
    idx = sorted({round(i * (len(items) - 1) / (k - 1)) for i in range(k)})
    j = 0
    while len(idx) < k:  # 四舍五入撞了，补上没选的
        if j not in idx:
            idx.append(j)
        j += 1
    return [items[i] for i in sorted(idx)]


def match_any(s, words):
    text = " ".join([s.name, s.major, s.city, s.note])
    return any(w and w in text for w in words)


def filt(schools, a):
    mine = set(re.split(r"[,，、+＋ ]+", " ".join(a.subjects))) if getattr(a, "subjects", None) else set()
    out, dropped = [], {"选科不符": 0, "排除": 0, "不在想去的范围": 0}
    for s in schools:
        if mine and not subj_ok(s.subj, mine):
            dropped["选科不符"] += 1
            continue
        if getattr(a, "exclude", None) and match_any(s, a.exclude):
            dropped["排除"] += 1
            continue
        if getattr(a, "only", None) and not match_any(s, a.only):
            dropped["不在想去的范围"] += 1
            continue
        out.append(s)
    return out, {k: v for k, v in dropped.items() if v}


# ---------- Excel ----------

FILL = {"冲": "FCE4D6", "稳": "FFF2CC", "保": "E2EFDA", "过保": "EDEDED", "难度大": "F8CBAD", "缺数据": "FFFFFF"}


def fmt_rank(v):
    return "" if v is None else f"{v:,.0f}"


def write_sheet(ws, title, rows_head, rows, band_col=None, widths=None):
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    ws.append([title])
    ws["A1"].font = Font(bold=True, size=13)
    ws.append(rows_head)
    thin = Side(style="thin", color="BBBBBB")
    for c in ws[2]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="D9E1F2")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = Border(top=thin, bottom=thin, left=thin, right=thin)
    for r in rows:
        ws.append(r)
        row = ws[ws.max_row]
        band = r[band_col] if band_col is not None else None
        for c in row:
            c.border = Border(top=thin, bottom=thin, left=thin, right=thin)
            c.alignment = Alignment(vertical="center", wrap_text=True)
            if band in FILL:
                c.fill = PatternFill("solid", fgColor=FILL[band])
            if isinstance(c.value, float):
                c.number_format = "0.00"
            elif isinstance(c.value, int) and c.value >= 1000:
                c.number_format = "#,##0"
    ws.freeze_panes = "A3"
    for i, w in enumerate(widths or [], 1):
        ws.column_dimensions[ws.cell(row=2, column=i).column_letter].width = w


def school_cols(years):
    return [f"{y}位次" for y in years]


def school_row(s, years, rank):
    return ([s.band, s.name, s.major] + [int(s.years[y][0]) if y in s.years else "" for y in years]
            + ["" if s.ref is None else int(round(s.ref)), "" if s.q is None else round(s.q, 2), ptxt(s.prob),
               "" if s.plan is None else int(s.plan), s.subj, s.city])


def notes_sheet(wb, rank, extra=()):
    ws = wb.create_sheet("说明")
    lines = [f"考生位次：{rank:,.0f}",
             "参考位次：近三年最低位次加权（最近一年权重最大，3:2:1）。位次比 = 参考位次 ÷ 考生位次，小于 1 表示往年要求比你靠前。",
             "梯度（默认）：冲 0.80～1.00；稳 1.00～1.20；保 1.20～1.60；大于 1.60 为「过保」（录取把握很大但可能浪费分数）；小于 0.80 为「难度大」。",
             "粗估把握：假设今年的录取位次在往年附近波动算出来的大概可能性，只用来排序参考，不是录取概率。",
             "平行志愿按「分数（位次）优先、遵循志愿」：轮到你时从第 1 个志愿往后检索，第一个够线的就投档，后面的不再看。所以要从难到易排，最后要有稳妥的保底。",
             "服从调剂：所填专业都录不上时，同意调到该院校（专业组）的其他专业；不服从的，专业录不上就会被退档，本批次一般只能等征集志愿。",
             "往年录取数据要从本省教育考试院、院校招生网、官方志愿填报指南核对；今年的招生计划、选科要求、专业组划分以今年公布的为准。",
             "本表只是辅助整理，最终志愿请考生和家长自己确认后在本省志愿填报系统里提交。"] + list(extra)
    for t in lines:
        ws.append([t])
    ws.column_dimensions["A"].width = 120


def need_rank(a):
    if a.rank is None or a.rank <= 0:
        raise hk.UserError("要给考生的全省位次：--rank 12345（只有分数的，先用 rank 命令拿一分一段表换算）")
    return float(a.rank)


def years_of(schools):
    return sorted({y for s in schools for y in s.years}, reverse=True)[:4]


# ---------- 命令：模板 ----------

def exam_year():
    import datetime as dt
    t = dt.date.today()
    return t.year + (1 if t.month >= 7 else 0)


def cmd_template(a):
    from openpyxl import Workbook
    from openpyxl.styles import Font
    Y = exam_year()
    ys = [Y - 1, Y - 2, Y - 3]
    wb = Workbook()
    ws = wb.active
    ws.title = "往年录取"
    head = ["院校", "专业组 / 专业", "选科要求", "城市", f"{Y}计划人数"] + [x for y in ys for x in (f"{y}最低分", f"{y}最低位次")] + ["备注"]
    ws.append(head)
    for c in ws[1]:
        c.font = Font(bold=True)
    ws.append(["示例大学（删掉这行）", "第 01 组（计算机类、电子信息类）", "物理+化学", "某市", 60, 600, 12000, 598, 12800, 601, 11500, "公办本科"])
    for i, w in enumerate([22, 30, 12, 10, 12] + [11] * 6 + [16], 1):
        ws.column_dimensions[ws.cell(row=1, column=i).column_letter].width = w
    ws2 = wb.create_sheet("一分一段表")
    ws2.append(["分数", "本段人数", "累计人数"])
    for c in ws2[1]:
        c.font = Font(bold=True)
    ws3 = wb.create_sheet("填写说明")
    for t in ["1. 「往年录取」一行一个院校专业组（或一个专业），最低分、最低位次照本省考试院公布的投档线 / 录取数据填，查不到的空着，不要估。",
              "2. 位次比分数重要：每年题目难度不同，分数没法直接比，位次（全省排名）可以比。只有分数的，用当年的一分一段表换成位次。",
              "3. 数据来源：本省教育考试院官网的历年投档线、院校本科招生网的分省录取数据、考试院出的志愿填报指南书。",
              f"4. 「{Y}计划人数」「选科要求」「专业组」以 {Y} 年公布的招生计划为准，和往年不一样的要在备注里写上。",
              "5. 「一分一段表」把本省今年的一分一段表抄进来或粘贴进来（分数、本段人数、累计人数），用来把分数换成位次。",
              "6. 填好后删掉示例行。"]:
        ws3.append([t])
    ws3.column_dimensions["A"].width = 110
    out = hk.new_path(a.out or "志愿数据模板.xlsx")
    wb.save(out)
    print(f"模板：{out}")
    print("「往年录取」一行一个院校专业组，填近三年的最低位次；填好后：plan 模板.xlsx --rank 你的位次")
    return 0


# ---------- 命令：排志愿 ----------

def cmd_plan(a):
    rank = need_rank(a)
    f, head, schools = load_schools(a.data, a.sheet)
    classify(schools, rank)
    cand, dropped = filt(schools, a)
    ratio = RATIO
    if a.ratio:
        try:
            ratio = tuple(int(x) for x in re.split(r"[:：,，]", a.ratio))
            assert len(ratio) == 3 and all(x >= 0 for x in ratio) and sum(ratio) > 0
        except (ValueError, AssertionError):
            raise hk.UserError("--ratio 写三个整数，冲:稳:保，比如 2:4:4") from None
    n = a.n
    pool = {b: sorted([s for s in cand if s.band == b], key=lambda s: s.q) for b in ("冲", "稳", "保")}
    want = [round(n * r / sum(ratio)) for r in ratio]
    want[1] += n - sum(want)
    take, carry = {}, 0
    for b, k in zip(("冲", "稳", "保"), want):  # 冲不够的名额顺延给稳，稳不够的顺延给保
        k += carry
        pref = [s for s in pool[b] if a.prefer and match_any(s, a.prefer)]
        rest = [s for s in pool[b] if s not in pref]
        got = pick_even(pref, k) if len(pref) >= k else pref + pick_even(rest, k - len(pref))
        take[b] = got
        carry = k - len(got)
    # 保的不够，再回头从稳、冲里补
    short = n - sum(len(v) for v in take.values())
    if short > 0:
        for b in ("稳", "冲"):
            more = [s for s in pool[b] if s not in take[b]]
            add = pick_even(more, min(short, len(more)))
            take[b] += add
            short -= len(add)
            if short <= 0:
                break
    chosen = sorted([s for v in take.values() for s in v], key=lambda s: s.q)
    years = years_of(schools)
    # 打印
    cnt = {b: len(take[b]) for b in take}
    print(f"读到 {len(schools)} 个院校专业（组）；考生位次 {rank:,.0f}。")
    if dropped:
        print("筛掉：" + "，".join(f"{k} {v} 个" for k, v in dropped.items()))
    allc = {b: sum(1 for s in cand if s.band == b) for b in ("难度大", "冲", "稳", "保", "过保", "缺数据")}
    print("候选分档：" + "，".join(f"{b} {v}" for b, v in allc.items() if v))
    print(f"\n志愿表（{len(chosen)} 个，冲 {cnt['冲']} / 稳 {cnt['稳']} / 保 {cnt['保']}，从难到易排）：")
    for i, s in enumerate(chosen, 1):
        print(f"{i:>3}. [{s.band}] {s.name} {s.major}  参考位次 {fmt_rank(s.ref)}  位次比 {s.q:.2f}  粗估把握 {ptxt(s.prob)}"
              + (f"  ⚠ {'；'.join(s.tips)}" if s.tips else ""))
    warns = []
    for b, k in zip(("冲", "稳"), want):
        if cnt[b] < k:
            warns.append(f"{b}的候选只有 {cnt[b]} 个（想要 {k} 个），差的名额顺延到后一档了。表里多加些位次比 {BANDS[b][0]:.2f}～{BANDS[b][1]:.2f} 的院校会更好。")
    if len(chosen) < n:
        warns.append(f"候选不够：要 {n} 个，只排出 {len(chosen)} 个。往表里多加些院校，特别是位次比 1.0～1.6 的稳、保。")
    if cnt["保"] < max(2, round(n * 0.2)):
        warns.append("保底偏少：最后要有几个位次比 1.3 以上、自己愿意去的院校，不然有滑档风险。")
    if allc.get("缺数据"):
        warns.append(f"有 {allc['缺数据']} 个没有往年位次，没参与排序，补上再跑。")
    for w in warns:
        print("⚠ " + w)
    # Excel
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "志愿表"
    hd = ["序号", "梯度", "院校", "专业组 / 专业"] + school_cols(years) + ["参考位次", "位次比", "粗估把握", "计划", "选科", "城市", "服从调剂（自己填 是/否）", "提示"]
    rows = [[i] + school_row(s, years, rank) + ["", "；".join(s.tips)] for i, s in enumerate(chosen, 1)]
    write_sheet(ws, f"志愿表草稿：考生位次 {rank:,.0f}，冲 {cnt['冲']} / 稳 {cnt['稳']} / 保 {cnt['保']}（从难到易）", hd, rows, band_col=1,
                widths=[6, 8, 22, 28] + [10] * len(years) + [10, 8, 10, 7, 12, 8, 14, 36])
    ws2 = wb.create_sheet("全部候选")
    hd2 = ["梯度", "院校", "专业组 / 专业"] + school_cols(years) + ["参考位次", "位次比", "粗估把握", "计划", "选科", "城市", "提示", "入选"]
    order = {"难度大": 0, "冲": 1, "稳": 2, "保": 3, "过保": 4, "缺数据": 5}
    allr = sorted(cand, key=lambda s: (order[s.band], s.q or 0))
    ids = {id(s) for s in chosen}
    write_sheet(ws2, "全部候选（按梯度、难度排）", hd2, [school_row(s, years, rank) + ["；".join(s.tips), "✔" if id(s) in ids else ""] for s in allr],
                band_col=0, widths=[8, 22, 28] + [10] * len(years) + [10, 8, 10, 7, 12, 8, 36, 6])
    notes_sheet(wb, rank, warns)
    out = hk.new_path(a.out or (f.parent / f"志愿表_{rank:.0f}.xlsx"))
    wb.save(out)
    print(f"\n已存：{out}（「志愿表」是草稿，「全部候选」可以自己挑着换）")
    print("下一步：和考生、家长一起换成真想去的院校专业，填上「服从调剂」，再跑 check 检查顺序和梯度。")
    return 0


# ---------- 命令：检查志愿表 ----------

def cmd_check(a):
    rank = need_rank(a)
    f, head, schools = load_schools(a.data, a.sheet)
    classify(schools, rank)
    ct = find_col(head, r"调剂")
    issues, notes = [], []
    seen = {}
    for i, s in enumerate(schools, 1):
        if (s.name, s.major) in seen:
            issues.append(f"第 {i} 个和第 {seen[(s.name, s.major)]} 个重复：{s.name} {s.major}")
        seen.setdefault((s.name, s.major), i)
    mine = set(re.split(r"[,，、+＋ ]+", " ".join(a.subjects))) if a.subjects else set()
    ok = [(i, s) for i, s in enumerate(schools, 1) if s.q is not None]
    # 1 顺序：找出最长的「从难到易」序列，不在里面的就是放错位置的
    m = len(ok)
    best, prev = [1] * m, [-1] * m
    for j in range(m):
        for i in range(j):
            if ok[j][1].q >= ok[i][1].q * 0.95 and best[i] + 1 > best[j]:
                best[j], prev[j] = best[i] + 1, i
    keep, j = set(), max(range(m), key=lambda k: best[k]) if m else -1
    while j >= 0:
        keep.add(j)
        j = prev[j]
    bad = [k for k in range(m) if k not in keep]
    for k in bad[:12]:
        pk, sk = ok[k]
        before = [ok[i] for i in sorted(keep) if i < k]
        after = [ok[i] for i in sorted(keep) if i > k]
        if before and sk.q < before[-1][1].q * 0.95:
            pi, si = before[-1]
            issues.append(f"顺序：第 {pk} 个「{sk.name} {sk.major}」（位次比 {sk.q:.2f}）比前面第 {pi} 个「{si.name} {si.major}」（{si.q:.2f}）还难，排在后面基本等于白填"
                          f"（平行志愿从前往后检索，前面够线就投档）。想冲它就往前挪。")
        elif after:
            pi, si = after[0]
            issues.append(f"顺序：第 {pk} 个「{sk.name} {sk.major}」（位次比 {sk.q:.2f}）比后面第 {pi} 个「{si.name} {si.major}」（{si.q:.2f}）容易，排得太靠前："
                          f"一旦在它这里投档，后面更好的就没机会了。往后挪到位次比差不多的位置。")
    if len(bad) > 12:
        issues.append(f"……还有 {len(bad) - 12} 个位置不对，建议按位次比从小到大重排")
    # 2 梯度断档
    seq = [ok[i] for i in sorted(keep)]
    for (pi, si), (pj, sj) in zip(seq, seq[1:]):
        if sj.q > si.q * 1.35 and si.q < 1.5:
            notes.append(f"梯度：第 {pi} 个到第 {pj} 个之间跳得大（位次比 {si.q:.2f} → {sj.q:.2f}），中间可以补几个过渡的。")
    # 3 分档
    cnt = {}
    for s in schools:
        cnt[s.band] = cnt.get(s.band, 0) + 1
    n = len(schools)
    if cnt.get("难度大"):
        notes.append(f"有 {cnt['难度大']} 个位次比低于 0.80（往年要求比你靠前两成以上），录取可能性很小，占着位置；除非今年有特殊情况，可以换掉。")
    if cnt.get("冲", 0) + cnt.get("难度大", 0) > n * 0.5:
        issues.append("冲的太多（超过一半），稳和保不够，容易滑档。")
    tail = [s for s in schools[-3:] if s.q is not None]
    if not tail or min(s.q for s in tail) < 1.2:
        issues.append("保底不够：最后几个志愿的位次比都不到 1.2，万一前面都没录上会滑档。最后放 2～3 个位次比 1.3 以上、确实愿意去的。")
    if cnt.get("过保", 0) > max(3, n * 0.2):
        notes.append(f"过保的有 {cnt['过保']} 个（位次比 1.60 以上），稳一点的可以往前提，或者换成更好一点的院校。")
    if cnt.get("缺数据"):
        notes.append(f"{cnt['缺数据']} 个没有往年位次，没法判断，查到了补上。")
    # 4 选科
    if mine:
        bad = [f"第 {i} 个 {s.name} {s.major}（要求 {s.subj}）" for i, s in enumerate(schools, 1) if not subj_ok(s.subj, mine)]
        if bad:
            issues.append("选科不符，填了也投不了：" + "；".join(bad[:8]))
    # 5 调剂
    if ct is None:
        notes.append("表里没有「服从调剂」这一列：每个院校专业组都要想清楚。不服从调剂的，所填专业都录不上就会被退档，本批次一般只能等征集志愿。")
    else:
        no = [f"第 {i} 个 {s.name}" for i, s in enumerate(schools, 1) if re.search(r"否|不|×|N", cell(s.row[ct]), re.I)]
        blank = [i for i, s in enumerate(schools, 1) if not cell(s.row[ct])]
        if no:
            issues.append("不服从调剂：" + "、".join(no[:10]) + "。位次比在 1.2 以下的（冲、稳）不服从调剂，退档风险最大；真不想去其他专业的，就别填这个院校。")
        if blank:
            notes.append(f"有 {len(blank)} 个没写服从不服从调剂，提交前要选。")
    # 输出
    print(f"检查 {f.name}：{n} 个志愿，考生位次 {rank:,.0f}。分档：" + "，".join(f"{b} {cnt[b]}" for b in ("难度大", "冲", "稳", "保", "过保", "缺数据") if cnt.get(b)))
    for i, s in enumerate(schools, 1):
        print(f"{i:>3}. [{s.band}] {s.name} {s.major}" + ("" if s.q is None else f"  位次比 {s.q:.2f}  粗估把握 {ptxt(s.prob)}") + (f"  ⚠ {'；'.join(s.tips)}" if s.tips else ""))
    print()
    if not issues and not notes:
        print("顺序、梯度、保底都没发现问题。")
    for t in issues:
        print("✘ " + t)
    for t in notes:
        print("⚠ " + t)
    years = years_of(schools)
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "检查结果"
    hd = ["序号", "梯度", "院校", "专业组 / 专业"] + school_cols(years) + ["参考位次", "位次比", "粗估把握", "计划", "选科", "城市", "服从调剂", "提示"]
    rows = [[i] + school_row(s, years, rank) + [cell(s.row[ct]) if ct is not None else "", "；".join(s.tips)] for i, s in enumerate(schools, 1)]
    write_sheet(ws, f"志愿表检查：考生位次 {rank:,.0f}", hd, rows, band_col=1, widths=[6, 8, 22, 28] + [10] * len(years) + [10, 8, 10, 7, 12, 8, 10, 36])
    notes_sheet(wb, rank, ["问题：" + t for t in issues] + ["提醒：" + t for t in notes])
    out = hk.new_path(a.out or (f.parent / f"{f.stem}_检查.xlsx"))
    wb.save(out)
    print(f"\n已存：{out}")
    return 0


# ---------- 命令：分数 ↔ 位次 ----------

def load_table(path, sheet=None):
    f, head, rows = read_rows(path, sheet or None)
    cs = find_col(head, r"分数|成绩|分值", need=True, what="分数")
    cc = find_col(head, r"累计")
    cn = find_col(head, r"本段|人数|同分")
    if cc is None and cn is None:
        raise hk.UserError("一分一段表要有「累计人数」或「本段人数」这一列")
    out = []
    for r in rows:
        r = list(r) + [None] * (len(head) - len(r))
        m = re.search(r"\d+(?:\.\d+)?", cell(r[cs]))
        if not m:
            continue
        sc = float(m.group())
        c = to_num(r[cc]) if cc is not None else None
        k = to_num(r[cn]) if cn is not None and cn != cc else None
        out.append([sc, k, c])
    out.sort(key=lambda x: -x[0])
    prev = 0
    for x in out:  # 缺累计的用本段人数累加，缺本段的用累计相减
        if x[2] is None:
            x[2] = prev + (x[1] or 0)
        if x[1] is None:
            x[1] = x[2] - prev
        prev = x[2]
    if not out:
        raise hk.UserError(f"{f.name} 里没读到分数")
    return f, out


def rank_of(tab, score):
    """-> (同分最前的名次 或 None（表里没这一分）, 累计人数, 表里对应的分数)"""
    for sc, k, c in tab:
        if sc <= score:
            return (c - k + 1 if sc == score else None), c, sc
    return None, tab[-1][2], tab[-1][0]


def score_of(tab, rank):
    for sc, k, c in tab:
        if c >= rank:
            return sc
    return tab[-1][0]


def cmd_rank(a):
    if a.score is None and a.rank is None:
        raise hk.UserError("写 --score 分数（换成位次）或 --rank 位次（换成分数）")
    f, tab = load_table(a.table, a.sheet)
    if a.score is not None:
        lo, c, sc = rank_of(tab, a.score)
        if sc != a.score:
            print(f"表里没有 {a.score:g} 分这一档，最接近的低一档是 {sc:g} 分（累计 {c:,.0f} 人）。")
        else:
            print(f"{a.score:g} 分：同分 {c - lo + 1:,.0f} 人，位次（累计人数）{c:,.0f}；同分考生排在第 {lo:,.0f}～{c:,.0f} 名之间。")
            print("志愿填报一般用「累计人数」当位次（有的省同分再按单科排，具体以考试院公布的为准）。")
        rank = c
    else:
        rank = a.rank
        print(f"位次 {rank:,.0f} 大约对应 {score_of(tab, rank):g} 分（{f.name}）。")
    for p in a.past or []:
        g, t2 = load_table(p, None)
        print(f"等位分：位次 {rank:,.0f} 在「{g.stem}」里大约是 {score_of(t2, rank):g} 分。")
    if a.past:
        print("等位分是用同一个位次去往年的一分一段表里找对应的分数，拿来和往年的录取最低分比，比直接拿分数比靠谱。")
    return 0


# ---------- 命令：规则 ----------

RULES = """平行志愿怎么投档（各省大同小异，以本省考试院的规定为准）
1. 分数优先：把考生按位次从前往后排，一个一个处理。
2. 遵循志愿：轮到你时，从你的第 1 个志愿开始往后看，第一个「你的位次够、还有名额」的院校（专业组 / 专业）就把档案投过去，后面的不再看。
3. 一次投档：投出去以后，如果被退档，本批次的平行志愿就用完了，一般只能等征集志愿或下一批次。
所以：志愿要从难到易排；排在后面却比前面还难的，等于白填；最后要有确实愿意去的保底。

三种填报模式
- 院校 + 专业组（例如江苏、广东等）：每个志愿是一个院校的一个专业组，组里有几个专业，有服从调剂的选项，调剂只在本组内。
- 专业 + 院校（例如浙江、山东等）：每个志愿是一个院校的一个专业，没有调剂，志愿个数多（几十到上百个）。
- 传统院校志愿（部分批次 / 部分省）：一个院校填几个专业，加服从调剂。

服从调剂
- 填了的专业都录不上，同意调到这个院校（专业组）里还有空位的其他专业。
- 不服从调剂又录不上所填专业，就会被退档，退档后本批次一般没机会了。
- 实在不能接受组里某个专业（比如学费很高的中外合作、不想学的专业），就别填这个专业组，而不是填了不服从。

冲稳保（本技能的默认梯度，可以改）
- 位次比 = 院校参考位次 ÷ 考生位次。参考位次是近三年最低位次加权（最近一年权重最大）。
- 冲 0.80～1.00；稳 1.00～1.20；保 1.20～1.60；大于 1.60 过保，小于 0.80 难度大。
- 默认比例 冲:稳:保 = 2:4:4，最后 2～3 个放位次比 1.3 以上的保底。

别忘了看
- 今年的招生计划和往年比，扩招一般会让录取位次往后走，缩招往前走。
- 选科要求、体检限制、单科成绩要求、外语语种、学费（中外合作）、校区（有的专业在外地校区）。
- 新增专业、新改名的院校没有往年数据，要找相近的专业参考，风险更大。
- 同一个学校隔年忽冷忽热（大小年），参考位次只是加权平均，波动大的要留余地。"""


def cmd_rules(a):
    print(RULES)
    return 0


def doctor():
    print(f"Python {platform.python_version()}（{platform.system()}）")
    import openpyxl
    print(f"openpyxl {openpyxl.__version__}")
    print("这个技能在本机算，不联网、不用 Key；不带任何院校的录取数据，数据由你从考试院、院校招生网查来填进表里。")
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="gk.py")
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("template", help="生成往年录取数据、一分一段表的 Excel 模板")
    c.add_argument("--out")
    for name, help_ in (("plan", "按位次分冲稳保，排出志愿表草稿"), ("check", "检查自己排好的志愿表：顺序、梯度、保底、调剂、选科")):
        c = s.add_parser(name, help=help_)
        c.add_argument("data")
        c.add_argument("--rank", type=float, help="考生全省位次")
        c.add_argument("--sheet")
        c.add_argument("--subjects", nargs="+", help="考生选科，比如 物理 化学 生物")
        c.add_argument("--out")
        if name == "plan":
            c.add_argument("--n", type=int, default=30, help="本省能填几个志愿（默认 30）")
            c.add_argument("--ratio", help="冲:稳:保，默认 2:4:4")
            c.add_argument("--prefer", nargs="+", help="优先的关键词（城市、专业、院校）")
            c.add_argument("--only", nargs="+", help="只要含这些关键词的")
            c.add_argument("--exclude", nargs="+", help="不要含这些关键词的（比如 中外合作 医学）")
    c = s.add_parser("rank", help="分数换位次、位次换分数、等位分（要一分一段表）")
    c.add_argument("--table", required=True, help="今年的一分一段表（Excel / CSV）")
    c.add_argument("--sheet")
    c.add_argument("--score", type=float)
    c.add_argument("--rank", type=float)
    c.add_argument("--past", nargs="+", help="往年的一分一段表，算等位分")
    s.add_parser("rules", help="平行志愿投档规则、调剂、冲稳保的说明")
    return hk.run(p, {"template": cmd_template, "plan": cmd_plan, "check": cmd_check, "rank": cmd_rank, "rules": cmd_rules}, argv)


if __name__ == "__main__":
    sys.exit(main())
