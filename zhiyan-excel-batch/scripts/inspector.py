"""数据体检：逐个文件、逐个工作表找出常见问题，生成「数据体检报告.md」和「处理方案.json」草稿。"""
from __future__ import annotations

import datetime as dt
import os
from collections import Counter, defaultdict
from dataclasses import dataclass
from pathlib import Path

from cells import (as_number, date_hinted, date_style, digits_len, display, has_fullwidth, id_hinted, id_text,
                   is_blank, lost_precision, norm_key, short, text_number, to_halfwidth)

# 问题类别（体检报告「发现的问题」表第二列）
K_COLNAME = "列名不一致"
K_HEADER = "列名有问题"
K_BLANK = "完全空白行"
K_MERGED = "合并单元格"
K_TEXTNUM = "文本型数字"
K_FW = "全角字符"
K_SPACE = "首尾空格"
K_DATE = "日期写法不统一"
K_DUP = "完全相同的行"
K_DUPKEY = "疑似重复"
K_IDNUM = "长数字存成了数字"
K_IDZERO = "长数字丢了前导0"
K_IDSCI = "长数字变成科学计数法"
KINDS = [K_COLNAME, K_HEADER, K_BLANK, K_MERGED, K_IDSCI, K_IDZERO, K_IDNUM, K_TEXTNUM, K_FW, K_SPACE, K_DATE, K_DUP,
         K_DUPKEY]

SYNONYMS = [
    ["姓名", "学生姓名", "名字", "申请人", "报名人", "参会人", "姓名（中文）"],
    ["学号", "学生学号", "学生编号"],
    ["手机号", "手机", "手机号码", "联系电话", "电话", "移动电话", "联系方式"],
    ["身份证号", "身份证", "身份证号码", "证件号码", "证件号"],
    ["学院", "所在学院", "院系", "所在院系", "学院名称", "单位", "所在单位"],
    ["专业", "所学专业", "专业名称"],
    ["年级", "入学年级", "所在年级"],
    ["性别"],
    ["导师", "导师姓名", "指导教师", "指导老师"],
    ["邮箱", "电子邮箱", "邮件", "Email", "E-mail", "email"],
    ["报名日期", "报名时间", "填报日期", "提交日期", "日期"],
    ["金额", "费用", "报名费", "缴费金额", "金额(元)", "金额（元）", "费用(元)", "费用（元）"],
    ["论文题目", "报告题目", "题目", "论文标题", "报告主题"],
    ["备注", "说明", "附注"],
]
_SYN = {to_halfwidth(n): i for i, g in enumerate(SYNONYMS) for n in g}
CAT_HINTS = ("学院", "院系", "单位", "部门", "专业", "年级", "性别", "类别", "类型", "组别", "分组", "身份", "职称")
KEY_PRIORITY = ("学号", "身份证", "证件号", "工号", "考生号", "准考证", "编号", "手机", "电话", "邮箱")


@dataclass
class Issue:
    kind: str
    file: str
    sheet: str
    where: str
    detail: str
    advice: str


def rows_text(nums, limit=15):
    nums = sorted(set(nums))
    parts, i = [], 0
    while i < len(nums):
        j = i
        while j + 1 < len(nums) and nums[j + 1] == nums[j] + 1:
            j += 1
        parts.append(f"{nums[i]}" if i == j else f"{nums[i]}–{nums[j]}")
        i = j + 1
    more = ""
    if len(parts) > limit:
        more = f" 等（共 {len(nums)} 行）"
        parts = parts[:limit]
    return "第 " + "、".join(parts) + " 行" + more


def col_letter(n):
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


# ---------------------------------------------------------------- 列的画像

def profile(t, col):
    vals = [r.raw.get(col) for r in t.rows]
    ne = [v for v in vals if not is_blank(v)]
    hint = date_hinted(col)
    num = sum(isinstance(v, (int, float)) and not isinstance(v, bool) for v in ne)
    tnum = sum(isinstance(v, str) and text_number(v) is not None for v in ne)
    dates = [date_style(v, hint)[0] for v in ne]
    nd = sum(d is not None for d in dates)
    n = len(ne)
    if n == 0:
        kind = "全部为空"
    elif hint and nd >= 0.6 * n:
        kind = "日期"
    elif not hint and nd == n and any(isinstance(v, (dt.date, dt.datetime)) for v in ne):
        kind = "日期"
    elif num + tnum >= 0.9 * n and (num + tnum) > 0:
        kind = "数字" if tnum == 0 else ("数字（存成文字）" if num == 0 else f"数字（其中 {tnum} 个存成文字）")
    elif num + tnum > 0 and num + tnum >= 0.5 * n:
        kind = "数字和文字混杂"
    else:
        kind = "文本"
    return {"n": len(vals), "blank": len(vals) - n, "kind": kind, "nonempty": ne,
            "distinct": len({norm_key(v) for v in ne}), "example": [short(v, 16) for v in ne[:3]]}


def is_id_col(col, prof):
    if id_hinted(col):
        return True
    ne = prof["nonempty"]
    if len(ne) < 3 or date_hinted(col):
        return False
    lens = [digits_len(v) for v in ne]
    ok = [x for x in lens if x]
    return len(ok) >= 0.8 * len(ne) and sorted(ok)[len(ok) // 2] >= 8


def id_typical_len(values):
    """标识列的标准位数：有以 0 开头的值、且多数值是同一位数时才返回。"""
    lens = Counter()
    zero = False
    for v in values:
        if isinstance(v, str):
            t = to_halfwidth(v).strip()
            if t.isdigit():
                lens[len(t)] += 1
                zero = zero or t.startswith("0")
        elif digits_len(v):
            lens[digits_len(v)] += 1
    if not lens or not zero:
        return None
    L, c = lens.most_common(1)[0]
    return L if c >= 0.6 * sum(lens.values()) else None


# ---------------------------------------------------------------- 一张表的检查

def check_table(t, id_cols, issues):
    f, s = t.file.name, t.sheet
    is_csv = t.file.suffix.lower() == ".csv"
    for note in t.header_notes:
        if "没有列名" in note or "不止一次" in note:
            issues.append(Issue(K_HEADER, f, s, f"第 {t.header_row} 行（表头）", note,
                                "在原表里补上或改好列名，或者在处理方案里按暂定的名字处理"))
    blank = [r.rowno for r in t.rows if all(is_blank(v) for v in r.raw.values()) and not r.mfill]
    if blank:
        issues.append(Issue(K_BLANK, f, s, rows_text(blank), f"{len(blank)} 行整行没有内容", "清洗时删除（会记录删了哪几行）"))
    for rng in getattr(t, "merged_data", []):
        issues.append(Issue(K_MERGED, f, s, rng[0], rng[1], rng[2]))
    profs = {}
    for c in t.columns:
        p = profile(t, c)
        profs[c] = p
        hint = date_hinted(c)
        ne_rows = [(r.rowno, r.raw.get(c)) for r in t.rows if not is_blank(r.raw.get(c))]
        if c in id_cols:
            L = id_typical_len([v for _, v in ne_rows])
            sci, zero, num = [], [], []
            for rn, v in ne_rows:
                if lost_precision(v):
                    sci.append((rn, v))
                elif L and digits_len(v) and digits_len(v) < L:
                    zero.append((rn, v))
                elif isinstance(v, (int, float)) and not isinstance(v, bool):
                    num.append((rn, v))
            if sci:
                ex = "；".join(f"第 {rn} 行「{display(v)}」" for rn, v in sci[:3])
                issues.append(Issue(K_IDSCI, f, s, f"列「{c}」{rows_text([x for x, _ in sci])}",
                                    f"{len(sci)} 个值变成了科学计数法或超过 15 位，后几位已经丢失（如 {ex}）",
                                    "这张表里已经找不回原来的号码，只能回原始来源（报名系统、原始登记表）补正；处理时原样保留并标出"))
            if zero:
                ex = "；".join(f"第 {rn} 行「{display(v)}」" for rn, v in zero[:3])
                issues.append(Issue(K_IDZERO, f, s, f"列「{c}」{rows_text([x for x, _ in zero])}",
                                    f"其他值都是 {L} 位、以 0 开头，这 {len(zero)} 个只有更少位数，疑似丢了前导 0（如 {ex}）",
                                    f"需确认：如果确实是丢了 0，可以在前面补 0 补足 {L} 位；不确定时请回原始来源核对"))
            if num:
                issues.append(Issue(K_IDNUM, f, s, f"列「{c}」{rows_text([x for x, _ in num])}",
                                    f"{len(num)} 个号码存成了数字（如 {display(num[0][1])}），Excel 里容易显示成科学计数法、"
                                    "再编辑时会丢 0", "处理时转成文本，数字一个不改"))
        else:
            numeric_col = p["kind"].startswith("数字")
            if numeric_col and not is_csv:
                tn = [rn for rn, v in ne_rows if isinstance(v, str) and text_number(v, halfwidth=False) is not None]
                if tn:
                    issues.append(Issue(K_TEXTNUM, f, s, f"列「{c}」{rows_text(tn)}",
                                        f"{len(tn)} 个数字存成了文字（Excel 里左上角有绿色小三角，求和时不计入）",
                                        "清洗时转成数字"))
        fw = [rn for rn, v in ne_rows if isinstance(v, str) and has_fullwidth(v.strip())]
        if fw:
            ex = next(v for rn, v in ne_rows if isinstance(v, str) and has_fullwidth(v.strip()))
            issues.append(Issue(K_FW, f, s, f"列「{c}」{rows_text(fw)}",
                                f"{len(fw)} 个值里有全角数字、字母或全角空格（如「{ex.strip()}」）", "清洗时转成半角"))
        sp = [rn for rn, v in ne_rows if isinstance(v, str) and v != v.strip()]
        if sp:
            issues.append(Issue(K_SPACE, f, s, f"列「{c}」{rows_text(sp)}",
                                f"{len(sp)} 个值前后有空格（看不见，但会让匹配、去重对不上）", "清洗时去掉首尾空格"))
        if p["kind"] == "日期":
            styles = defaultdict(list)
            bad = []
            for rn, v in ne_rows:
                st, _ = date_style(v, hint)
                (styles[st].append(rn) if st else bad.append(rn))
            if len(styles) > 1 or bad:
                parts = [f"{k} {len(v)} 个（{rows_text(v, 4)}）" for k, v in styles.items()]
                if bad:
                    parts.append(f"认不出的 {len(bad)} 个（{rows_text(bad, 4)}）")
                issues.append(Issue(K_DATE, f, s, f"列「{c}」", "；".join(parts),
                                    "清洗时统一成 YYYY-MM-DD" + ("；认不出的原样保留，请人工核对" if bad else "")))
    # 完全相同的行
    groups = defaultdict(list)
    for r in t.rows:
        if all(is_blank(v) for v in r.raw.values()):
            continue
        key = tuple(norm_key(r.raw.get(c)) for c in t.columns)
        groups[key].append(r.rowno)
    dups = [g for g in groups.values() if len(g) > 1]
    for g in dups:
        issues.append(Issue(K_DUP, f, s, rows_text(g), f"这 {len(g)} 行每一列都相同",
                            "去重时只保留一行（需确认保留哪一条）"))
    t.exact_dup_groups = [set(g) for g in dups]
    return profs


def merged_regions(sh, t):
    """数据区里的合并单元格区域：[(位置, 说明, 建议)]；表头上方的合并（标题）只记说明。"""
    out, above = [], []
    hdr = t.header_row
    for r1, c1, r2, c2 in sh.merged:
        rng = f"{col_letter(c1)}{r1}:{col_letter(c2)}{r2}"
        if r2 < hdr:
            above.append(rng)
            continue
        if r1 <= hdr:
            above.append(rng)
            continue
        cols = [t_col for j, t_col in enumerate(_cols_by_index(sh, t)) if c1 <= j + 1 <= c2 and t_col]
        v = sh.grid[r1 - 1][c1 - 1] if r1 - 1 < len(sh.grid) else None
        out.append((rng, f"{'、'.join('「' + c + '」' for c in cols)}列第 {r1}–{r2} 行合并成一格，内容「{short(v, 12, False)}」只写在第一行",
                    "清洗时拆开，把内容向下填到每一行（只填这些合并格，不填其他空格）"))
    return out, above


def _cols_by_index(sh, t):
    from xlio import clean_header
    hdr = sh.grid[t.header_row - 1] if t.header_row - 1 < len(sh.grid) else []
    names = []
    used = Counter()
    for j, v in enumerate(hdr):
        c = clean_header(v)
        if c:
            used[c] += 1
            names.append(c if used[c] == 1 else f"{c}_{used[c]}")
        else:
            names.append(f"未命名列{j + 1}" if f"未命名列{j + 1}" in t.columns else None)
    return names


# ---------------------------------------------------------------- 多张表之间

def syn_key(c):
    return _SYN.get(to_halfwidth(c), ("名", c))


def suggest_mapping(tables):
    """多张要合并的表：返回 {原列名: 统一列名}，以及每对的说明。"""
    cols_of = [set(t.columns) for t in tables]
    order = []
    for t in tables:
        for c in t.columns:
            if c not in order:
                order.append(c)
    groups = defaultdict(list)
    for c in order:
        groups[syn_key(c)].append(c)
    mapping = {}
    # 同义词组
    for key, names in groups.items():
        if len(names) < 2:
            continue
        if any(sum(n in cs for n in names) > 1 for cs in cols_of):
            continue   # 同一张表里同时有两个名字，说明不是同一列
        cnt = Counter(n for cs in cols_of for n in names if n in cs)
        target = max(names, key=lambda n: (cnt[n], -order.index(n)))
        for n in names:
            if n != target:
                mapping[n] = target
    # 名字互相包含（不在同义词表里的）
    rest = [c for c in order if c not in mapping and not all(c in cs for cs in cols_of)]
    for a in rest:
        for b in rest:
            if a == b or a in mapping or b in mapping or len(min(a, b, key=len)) < 2:
                continue
            if (a in b or b in a) and not any(a in cs and b in cs for cs in cols_of):
                ca = sum(a in cs for cs in cols_of)
                cb = sum(b in cs for cs in cols_of)
                src, dst = (a, b) if (ca, -order.index(a)) < (cb, -order.index(b)) else (b, a)
                mapping[src] = dst
    return mapping


def group_tables(tables, mapping_fn=suggest_mapping):
    """把列名大体相同的表归成一组（要合并的），返回 (主组, 其他表)。"""
    groups = []
    for t in tables:
        placed = False
        for g in groups:
            m = mapping_fn(g + [t])
            a = {m.get(c, c) for x in g for c in x.columns}
            b = {m.get(c, c) for c in t.columns}
            if len(a & b) >= 0.5 * min(len(a), len(b)) and len(a & b) >= 2:
                g.append(t)
                placed = True
                break
        if not placed:
            groups.append([t])
    groups.sort(key=lambda g: (-len(g), -sum(len(x.rows) for x in g)))
    return groups[0], [t for g in groups[1:] for t in g]


def pick_key(cols, id_cols):
    for h in KEY_PRIORITY:
        for c in cols:
            if c in id_cols and h in c:
                return c
    for c in cols:
        if c in id_cols:
            return c
    return None


# ---------------------------------------------------------------- 体检主流程

class Inspection:
    def __init__(self):
        self.tables = []          # 读到的表
        self.sheets = {}          # 表名 → Sheet
        self.notes = []           # 一般说明（不算问题）
        self.issues = []
        self.profiles = {}        # 表名 → {列: 画像}
        self.mapping = {}
        self.main = []            # 要合并的表
        self.others = []          # 其他表（可能用来匹配）
        self.id_cols = set()
        self.key = None
        self.pad = None


def _source_names(sheets_by_file):
    names, used = {}, set()
    for f, shs in sheets_by_file:
        for sh in shs:
            base = f.stem if len(shs) == 1 else f"{f.stem}_{sh.name}"
            n, k = base, 2
            while n in used:
                n, k = f"{base}_{k}", k + 1
            used.add(n)
            names[(f, sh.name)] = n
    return names


def inspect_files(paths):
    from xlio import collect_files, lock_file, read_sheets, to_table, detect_header
    from cells import UserError
    I = Inspection()
    files, skipped = collect_files(paths)
    I.notes += skipped
    loaded = []
    for f in files:
        if lock_file(f):
            I.notes.append(f"「{f.name}」好像正在 Excel 或 WPS 里打开着（同一文件夹里有它的临时文件）。读取不受影响，"
                           "但处理前最好先关掉，避免还没保存的修改没被读到。")
        shs = []
        for sh in read_sheets(f):
            if not sh.grid:
                I.notes.append(f"{sh.label} 是空的，跳过。")
                continue
            if detect_header(sh.grid) is None:
                I.notes.append(f"{sh.label} 里没找到像表头的一行（可能是说明页），跳过。如果它是要处理的数据，请告诉 Codex 表头在第几行。")
                continue
            shs.append(sh)
        loaded.append((f, shs))
    names = _source_names(loaded)
    for f, shs in loaded:
        for sh in shs:
            t = to_table(sh, names[(f, sh.name)])
            I.tables.append(t)
            I.sheets[t.name] = sh
            t.merged_data, above = merged_regions(sh, t)
            if t.title_rows:
                I.notes.append(f"{sh.label}：表头在第 {t.header_row} 行，上面的{rows_text(t.title_rows)}是标题或说明，处理时跳过"
                               + (f"（其中合并单元格 {'、'.join(above)}）" if above else ""))
            if sh.encoding:
                I.notes.append(f"{sh.label}：文字编码是 {sh.encoding}，已自动识别")
            if sh.hidden:
                I.notes.append(f"{sh.label} 是隐藏的工作表，也一起读了；不需要的话告诉 Codex 去掉")
            if not t.rows:
                I.notes.append(f"{sh.label} 只有表头，没有数据")
    if not I.tables:
        raise UserError("没有读到任何数据表。" + ("".join(I.notes) if I.notes else "请确认文件里有表头和数据。"))
    I.main, I.others = group_tables(I.tables) if len(I.tables) > 1 else (I.tables, [])
    I.mapping = suggest_mapping(I.main) if len(I.main) > 1 else {}
    for t in I.tables:
        for c in t.columns:
            if is_id_col(c, profile(t, c)):
                I.id_cols.add(c)
                if t in I.main:
                    I.id_cols.add(I.mapping.get(c, c))
    # 列名不一致
    for src, dst in I.mapping.items():
        for t in I.main:
            if src in t.columns:
                others = [x.name for x in I.main if dst in x.columns]
                I.issues.append(Issue(K_COLNAME, t.file.name, t.sheet, f"列「{src}」",
                                      f"其他表（{'、'.join(others[:3])}）叫「{dst}」",
                                      f"合并时当作同一列「{dst}」（需确认）"))
    for t in I.tables:
        ids = {c for c in t.columns if c in I.id_cols or (t in I.main and I.mapping.get(c, c) in I.id_cols)}
        I.profiles[t.name] = check_table(t, ids, I.issues)
    _key_dups(I)
    I.issues.sort(key=lambda x: (KINDS.index(x.kind), x.file, x.sheet))
    return I


def _mapped_cols(I):
    cols = []
    for t in I.main:
        for c in t.columns:
            m = I.mapping.get(c, c)
            if m not in cols:
                cols.append(m)
    return cols


def _key_dups(I):
    def scan(tables, key_of):
        occ = defaultdict(list)
        vals = []
        for t in tables:
            kc = key_of(t)
            if kc:
                vals += [r.raw.get(kc) for r in t.rows]
        pad = id_typical_len([v for v in vals if not is_blank(v)])
        for t in tables:
            kc = key_of(t)
            if not kc:
                continue
            for r in t.rows:
                k = norm_key(r.raw.get(kc), pad)
                if k:
                    occ[k].append((t, r))
        return occ, pad

    main_cols = _mapped_cols(I)
    I.key = pick_key(main_cols, I.id_cols)
    if I.key:
        inv = lambda t: next((c for c in t.columns if I.mapping.get(c, c) == I.key), None)  # noqa: E731
        occ, I.pad = scan(I.main, inv)
        _report_dups(I, occ, I.key)
    for t in I.others:
        kc = pick_key(t.columns, I.id_cols)
        if kc:
            occ, _ = scan([t], lambda x: kc)
            _report_dups(I, occ, kc)


def _report_dups(I, occ, key):
    for k, items in occ.items():
        if len(items) < 2:
            continue
        t0 = items[0][0]
        if len({t.name for t, _ in items}) == 1:
            rows = {r.rowno for _, r in items}
            if any(rows <= g for g in getattr(t0, "exact_dup_groups", [])):
                continue
        where = "；".join(f"{t.file.name}{'／' + t.sheet if t.sheet else ''} 第 {r.rowno} 行" for t, r in items)
        cross = len({t.name for t, _ in items}) > 1
        I.issues.append(Issue(K_DUPKEY, t0.file.name if not cross else "（多个文件）", t0.sheet if not cross else "",
                              f"「{key}」{k}", f"出现 {len(items)} 次：{where}",
                              f"去重时按「{key}」只保留一条（需确认保留第一条还是最后一条）"))


# ---------------------------------------------------------------- 处理方案草稿

def rel_path(f: Path, base: Path) -> str:
    """方案里的文件路径：离得近就写相对路径（整个文件夹挪走也能用），离得远写完整路径。"""
    try:
        r = os.path.relpath(f, base)
    except ValueError:          # Windows 上不在同一个盘
        return str(f)
    return str(f) if r.count("..") > 2 else r


def draft_plan(I, out_dir: Path):
    from xlio import md5
    inputs = []
    for t in I.tables:
        d = {"名称": t.name, "文件": rel_path(t.file, out_dir)}
        if t.sheet:
            d["工作表"] = t.sheet
        d["表头行"] = t.header_row
        d["_指纹"] = md5(t.file)
        inputs.append(d)
    steps = []
    main = I.main[0].name if len(I.main) == 1 else "合并结果"
    if len(I.main) > 1:
        steps.append({"类型": "合并", "表": [t.name for t in I.main], "结果表": main, "列名对应": dict(I.mapping),
                      "_说明": "列名对应是根据列名猜的，需要和用户确认；左边是原列名，右边是合并后的列名"})
    steps.append(_clean_step(I, I.main, main, I.mapping))
    if I.key:
        steps.append({"类型": "去重", "表": main, "按列": [I.key], "保留": "第一条",
                      "_说明": "按哪几列判断是同一个人、保留第一条还是最后一条，需要和用户确认"})
    main_cols = _mapped_cols(I)
    main_syn = {syn_key(c) for c in main_cols}
    for t in I.others:
        if not I.key:
            break
        lk = next((c for c in t.columns if c == I.key or syn_key(c) == syn_key(I.key)), None)
        if not lk:
            continue
        bring = [c for c in t.columns if c != lk and syn_key(c) not in main_syn]
        if not bring:
            continue
        steps.insert(len(steps) - (1 if steps[-1]["类型"] == "去重" else 0), _clean_step(I, [t], t.name, {}))
        steps.append({"类型": "匹配", "表": main, "查找表": t.name, "按列": I.key, "查找表的列": lk, "带过来的列": bring,
                      "_说明": f"类似 VLOOKUP：按「{I.key}」到「{t.name}」里查，把右边这些列带过来"})
    prof_all = {}
    for t in I.main:
        for c, p in I.profiles[t.name].items():
            prof_all.setdefault(I.mapping.get(c, c), []).append(p)
    cat = None
    for h in CAT_HINTS:
        for c in main_cols:
            ps = prof_all.get(c, [])
            if h in c and c not in I.id_cols and ps and all(p["kind"] == "文本" for p in ps):
                cat = cat or c
    nums = [c for c in main_cols if c not in I.id_cols and prof_all.get(c)
            and all(p["kind"].startswith("数字") or p["kind"] == "全部为空" for p in prof_all[c])
            and any(p["kind"].startswith("数字") for p in prof_all[c]) and not date_hinted(c)
            and not any(x in c for x in ("序号", "年级", "年份", "届", "编号"))]
    if cat:
        vals = [{"列": I.key, "方式": "计数", "名称": "人数"} if I.key else {"方式": "计数", "名称": "行数"}]
        vals += [{"列": n, "方式": "求和"} for n in nums[:3]]
        steps.append({"类型": "透视汇总", "表": main, "行": [cat], "值": vals, "结果表": f"按{cat}汇总",
                      "_说明": "按需要修改：行（按什么分组）、列（可选，再按什么分列）、值（求和 / 计数 / 平均 / 最大 / 最小）"})
    steps.append({"类型": "格式统一", "表头加粗": True, "冻结首行": True, "列宽自适应": True, "筛选按钮": True,
                  "日期格式": "yyyy-mm-dd", **({"数字格式": {n: "0.00" for n in nums[:3]}} if nums else {})})
    return {
        "说明": "这是根据体检结果自动生成的处理方案。列名对应、按哪几列去重、保留哪一条要先和用户确认；"
                "不需要的步骤可以删掉，要加步骤告诉 Codex 即可。以 _ 开头的字段是备注，运行时忽略。",
        "输入": inputs,
        "标识列": sorted(c for c in I.id_cols if c in main_cols or any(c in t.columns for t in I.others)),
        "_标识列说明": "学号、身份证号、手机号这类号码列：一律按文本处理，不转成数字，结果里逐字核对",
        "步骤": steps,
        "输出": {"文件夹": "", "加来源列": True, "复制原文件": False,
                 "_说明": "文件夹留空时，结果放在第一个输入文件旁边新建的「Excel批处理_…」文件夹里，不覆盖旧结果"},
    }


def _clean_step(I, tables, name, mapping):
    fill, tonum, dates, pad = [], [], [], {}
    for t in tables:
        profs = I.profiles[t.name]
        is_csv = t.file.suffix.lower() == ".csv"
        for c in t.columns:
            m = mapping.get(c, c)
            p = profs[c]
            if any(c in r.mfill for r in t.rows) and not p["kind"].startswith("数字") and m not in fill:
                fill.append(m)
            if m in I.id_cols:
                continue
            if p["kind"] == "日期" and m not in dates:
                dates.append(m)
            elif p["kind"].startswith("数字") and m not in tonum and not date_hinted(c):
                if is_csv or any(isinstance(v, str) for v in p["nonempty"]):
                    tonum.append(m)
    for x in I.issues:
        if x.kind == K_IDZERO and any(t.file.name == x.file and t.sheet == x.sheet for t in tables):
            col = x.where.split("」")[0].lstrip("列「")
            L = int(x.detail.split("都是 ")[1].split(" 位")[0])
            pad[mapping.get(col, col)] = L
    st = {"类型": "清洗", "表": name, "删除空白行": True, "去首尾空格": True, "全角转半角": True}
    if fill:
        st["向下填充合并单元格"] = fill
    if tonum:
        st["转成数字"] = tonum
    if dates:
        st["统一日期"] = dates
    if pad:
        st["补齐前导0"] = pad
        st["_补齐前导0说明"] = "体检发现这些号码疑似丢了开头的 0。确认确实是丢了 0 才保留这一项，否则删掉"
    return st


# ---------------------------------------------------------------- 体检报告

def _md(s):
    return str(s).replace("|", "／").replace("\n", " ")


def describe_step(st):
    t = st["类型"]
    if t == "合并":
        mp = st.get("列名对应") or {}
        return (f"把 {'、'.join('「' + x + '」' for x in st['表'])} 上下拼成一张表「{st.get('结果表', '合并结果')}」，"
                "每行加上来源文件、来源工作表、原行号" + (f"；列名按第三节的对应合并（{len(mp)} 处，需确认）" if mp else ""))
    if t == "清洗":
        parts = ["删除完全空白的行", "去掉首尾空格", "全角转半角", "学号等号码列保持文本"]
        if st.get("向下填充合并单元格"):
            parts.append(f"拆开合并单元格并向下填充（{'、'.join(st['向下填充合并单元格'])}）")
        if st.get("转成数字"):
            parts.append(f"文字转成数字（{'、'.join(st['转成数字'])}）")
        if st.get("统一日期"):
            parts.append(f"日期统一成 YYYY-MM-DD（{'、'.join(st['统一日期'])}）")
        if st.get("补齐前导0"):
            parts.append("补齐丢掉的前导 0（" + "、".join(f"{c} 补足 {n} 位" for c, n in st["补齐前导0"].items()) + "，需确认）")
        return f"清洗「{st['表']}」：" + "；".join(parts)
    if t == "去重":
        return f"在「{st['表']}」里按「{'、'.join(st['按列'])}」去重，相同的保留{st.get('保留', '第一条')}（需确认）；删掉的行单独列出"
    if t == "匹配":
        return (f"按「{st['按列']}」到「{st['查找表']}」里查找，把「{'、'.join(st['带过来的列'])}」带过来（类似 VLOOKUP）；"
                "匹配不上、一对多的行单独列出")
    if t == "透视汇总":
        v = "、".join((x.get("名称") or f"{x.get('列')}{x.get('方式')}") for x in st["值"])
        return f"按「{'、'.join(st['行'])}」汇总：{v}（最后一行是总计，会和明细合计核对）"
    if t == "格式统一":
        return "统一格式：表头加粗、冻结首行、加筛选按钮、列宽自适应、日期显示成 YYYY-MM-DD"
    return t


def write_report(I, plan, path: Path):
    L = []
    n_rows = sum(len(t.rows) for t in I.tables)
    files = sorted({t.file.name for t in I.tables})
    L.append("# 数据体检报告")
    L.append("")
    L.append(f"- 体检时间：{dt.datetime.now():%Y-%m-%d %H:%M}")
    L.append(f"- 读了 {len(files)} 个文件、{len(I.tables)} 个工作表，共 {n_rows} 行数据")
    L.append("- 原文件：只读，没有任何改动")
    kinds = Counter(x.kind for x in I.issues)
    if I.issues:
        L.append(f"- 结论：发现 {len(kinds)} 类、{len(I.issues)} 处问题，见第二节；处理前请先看第五节「需要你确认的事」")
    else:
        L.append("- 结论：没发现需要处理的问题")
    L.append("")
    L.append("## 一、读到的表")
    for n, t in enumerate(I.tables, 1):
        L.append("")
        L.append(f"### {n}. {t.file.name}" + (f" ／ 工作表「{t.sheet}」" if t.sheet else "") + f"（下文简称「{t.name}」）")
        L.append("")
        if t.rows:
            L.append(f"表头在第 {t.header_row} 行，数据在第 {t.rows[0].rowno}–{t.rows[-1].rowno} 行，共 {len(t.rows)} 行。")
        else:
            L.append(f"表头在第 {t.header_row} 行，没有数据。")
        L.append("")
        L.append("| 列 | 列名 | 内容 | 空着的格 | 举例 |")
        L.append("|---|---|---|---|---|")
        profs = I.profiles.get(t.name, {})
        for j, c in enumerate(t.columns, 1):
            p = profs.get(c) or profile(t, c)
            kind = p["kind"] + ("（号码列，按文本处理）" if c in I.id_cols or I.mapping.get(c, c) in I.id_cols else "")
            L.append(f"| {j} | {_md(c)} | {_md(kind)} | {p['blank']} | {_md('、'.join(p['example']))} |")
    L.append("")
    L.append("## 二、发现的问题")
    L.append("")
    if I.issues:
        L.append("| # | 问题 | 文件 | 工作表 | 位置 | 说明 | 建议 |")
        L.append("|---|---|---|---|---|---|---|")
        for n, x in enumerate(I.issues, 1):
            L.append(f"| {n} | {x.kind} | {_md(x.file)} | {_md(x.sheet or '—')} | {_md(x.where)} | {_md(x.detail)} | {_md(x.advice)} |")
        L.append("")
        L.append("行号都是原文件里的行号（在 Excel 左边看到的数字），可以直接打开原表对照。")
    else:
        L.append("没发现问题。")
    L.append("")
    L.append("## 三、建议的列名对应（需确认）")
    L.append("")
    if I.mapping:
        L.append("几张表里名字不同、但看起来是同一列的，合并时打算当作一列：")
        L.append("")
        L.append("| 原列名 | 合并后叫 | 出现在 |")
        L.append("|---|---|---|")
        for a, b in I.mapping.items():
            L.append(f"| {_md(a)} | {_md(b)} | {_md('、'.join(t.name for t in I.main if a in t.columns))} |")
        L.append("")
        L.append("这是按列名猜的，请逐条确认；不是同一列的，告诉 Codex 去掉那一条。")
    elif len(I.main) > 1:
        L.append("几张表的列名完全一致，不需要对应。")
    else:
        L.append("只有一张主表，不涉及合并。")
    if I.others:
        L.append("")
        L.append(f"列名和主表差别较大、没有放进合并的表：{'、'.join('「' + t.name + '」' for t in I.others)}。"
                 "处理方案里把它们当作查找表（按学号等关键列把信息带过来）。")
    L.append("")
    L.append("## 四、建议的处理步骤")
    L.append("")
    for n, st in enumerate(plan["步骤"], 1):
        L.append(f"{n}. {describe_step(st)}")
    L.append("")
    L.append("处理结果会放在新的文件夹里，原文件不动；处理完会自动核对行数、合计和号码，核对不通过的结果不能用。")
    L.append("")
    L.append("## 五、需要你确认的事")
    L.append("")
    asks = []
    if I.mapping:
        asks.append("第三节的列名对应是否都对")
    if I.key:
        asks.append(f"是否按「{I.key}」判断同一个人；重复的保留第一条（最早的）还是最后一条（最新的）")
    if kinds.get(K_IDZERO):
        asks.append("疑似丢了前导 0 的号码，是否按标准位数在前面补 0（不确定就不补，回原始来源核对）")
    if kinds.get(K_IDSCI):
        asks.append("变成科学计数法的号码已经丢了后几位，表格里找不回来，需要从原始来源重新获取")
    if kinds.get(K_MERGED):
        asks.append("合并单元格拆开后，是否把内容向下填到每一行")
    if I.others:
        asks.append("从查找表里要带过来哪几列")
    asks.append("最后要不要按某一列拆分（拆成多个工作表或多个文件）、要不要汇总表")
    for a in asks:
        L.append(f"- {a}")
    if I.notes:
        L.append("")
        L.append("## 附：读取时的说明")
        L.append("")
        for x in I.notes:
            L.append(f"- {x}")
    L.append("")
    path.write_text("\n".join(L), encoding="utf-8")
    return path
