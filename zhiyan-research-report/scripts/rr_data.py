"""读问卷导出的 Excel / CSV（问卷星、腾讯问卷、金数据、自己整理的都行），认出每一题是什么题型。"""
from __future__ import annotations

import csv
import io
import math
import re
from collections import Counter, OrderedDict
from pathlib import Path

import hk_route as hk

MISSING = {"", "na", "n/a", "nan", "null", "none", "-", "—", "(跳过)", "（跳过）", "跳过", "(空)", "#n/a", "缺失"}
META = re.compile(r"^(序号|编号|id|答卷编号|提交答卷时间|提交时间|开始时间|结束时间|答题时间|开始答题时间|所用时间|答题时长|用时|"
                  r"来源|来源详情|来自ip|ip|ip地址|ip来源|地理位置|总分|得分|用户id|openid|微信昵称|昵称|设备|浏览器|操作系统)$", re.I)
PRIVATE = re.compile(r"(姓名|名字|手机|电话|联系方式|邮箱|e-?mail|身份证|学号|工号|微信号|qq|住址|家庭地址)", re.I)
TIME_COL = re.compile(r"^(提交答卷时间|提交时间|结束时间|答题时间)$")
DUR_COL = re.compile(r"^(所用时间|答题时长|用时)$")
IP_COL = re.compile(r"^(来自ip|ip|ip地址)$", re.I)
HINT = [("multi", re.compile(r"[（(【\[]?多选|多项选择|可多选")), ("text", re.compile(r"填空|开放|简答|请写|请填写|意见|建议")),
        ("single", re.compile(r"[（(【\[]单选|单项选择"))]
TAG = re.compile(r"\s*[（(【\[](单选题?|多选题?|填空题?|量表题?|矩阵.*?|排序题?|必答|选填|可多选|最多选\d+项|限选\d+项)[）)】\]]\s*")
SEP = re.compile(r"\s*[┋|]\s*")
SEP2 = re.compile(r"\s*[;；]\s*")

LK_WORDS = "满意|同意|符合|重要|愿意|喜欢|了解|熟悉|赞成|支持|有帮助|有用|认可|放心|方便|可能"
LK = [
    (re.compile(rf"^(非常|很|极其|完全)不({LK_WORDS})$"), 1),
    (re.compile(rf"^(不太|比较不|较不|不大|不)({LK_WORDS})$"), 2),
    (re.compile(r"^(一般|中立|说不清|不确定|还行|普通|中等|一般般|无所谓|不好说|中立/不确定)$"), 3),
    (re.compile(rf"^(比较|较为|较|还算|基本)?({LK_WORDS})$"), 4),
    (re.compile(rf"^(非常|很|特别|十分|完全)({LK_WORDS})$"), 5),
    (re.compile(r"^(从不|从来不|从未|没有过)$"), 1), (re.compile(r"^(很少|偶尔|极少)$"), 2),
    (re.compile(r"^(有时|有时候|一般)$"), 3), (re.compile(r"^(经常|常常|较多)$"), 4), (re.compile(r"^(总是|一直|每次|几乎总是)$"), 5),
    (re.compile(r"^(非常差|很差)$"), 1), (re.compile(r"^(差|较差|比较差)$"), 2), (re.compile(r"^(好|较好|比较好)$"), 4),
    (re.compile(r"^(非常好|很好)$"), 5),
]


def is_missing(v):
    return v is None or (isinstance(v, float) and math.isnan(v)) or str(v).strip().lower() in MISSING


def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return None if isinstance(v, float) and math.isnan(v) else float(v)
    s = str(v).strip().replace(",", "")
    try:
        return float(s)
    except ValueError:
        return None


def text(v):
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return re.sub(r"\s+", " ", str(v).strip())


def strip_opt(s):
    """去掉选项前面的 A. B、 这类序号"""
    return re.sub(r"^[A-Za-z][.．、)）]\s*(?=\S)", "", s).strip()


def likert(s):
    s = re.sub(r"[\s。]", "", strip_opt(s))
    s = re.sub(r"^\d+[.．、:：\-]?|[(（]?\d+分?[)）]?$", "", s)
    for rx, v in LK:
        if rx.match(s):
            return v
    return None


def clean_title(name):
    t = TAG.sub("", str(name)).strip()
    t = re.sub(r"^\s*(Q|q|第)?\d+(\.\d+)?(题)?[、.．:：)）\s]+(?=\S)", "", t)
    return t.rstrip("：:？?　 ") + ("？" if re.search(r"[？?]\s*$", t) else "")


def first_num(s):
    m = re.search(r"\d+(\.\d+)?", s.replace(",", ""))
    return float(m.group()) if m else None


SEQS = [
    "大一 大二 大三 大四 大五 研一 研二 研三 研究生 硕士 博士",
    "初一 初二 初三 高一 高二 高三",
    "一年级 二年级 三年级 四年级 五年级 六年级 七年级 八年级 九年级",
    "小学 初中 高中 中专 职高 技校 中专/高中 高中/中专 大专 专科 本科 硕士 硕士研究生 研究生 博士 博士研究生",
    "初级 中级 副高级 副高 高级 正高级 正高",
    "从不 很少 偶尔 有时 经常 总是",
    "男 女",
]


def seq_order(rest):
    for line in SEQS:
        seq = line.split()
        if all(strip_opt(o) in seq for o in rest):
            return sorted(rest, key=lambda o: seq.index(strip_opt(o)))
    return None


def order_options(opts, counts, scores=None):
    if scores and all(o in scores for o in opts):
        return sorted(opts, key=lambda o: scores[o])
    other = [o for o in opts if re.match(r"^(其他|其它|以上都不|都不|没有|无)", strip_opt(o))]
    rest = [o for o in opts if o not in other]
    so = seq_order(rest) if len(rest) >= 2 else None
    if so:
        return so + other
    if rest and all(re.match(r"^[A-Za-z][.．、)）]", o) for o in rest):
        return sorted(rest) + other
    nums = [first_num(o) for o in rest]
    if rest and len(rest) >= 3 and all(n is not None for n in nums) and \
            sum(bool(re.search(r"\d", o)) for o in rest) == len(rest):
        bump = {o: (first_num(o) - (0.5 if re.search(r"以下|以内|不到|不满|低于|未满", o) else 0)
                    + (0.5 if re.search(r"以上|及以上|超过|多于", o) else 0)) for o in rest}
        return sorted(rest, key=lambda o: bump[o]) + other
    return sorted(rest, key=lambda o: -counts[o]) + other


class Q:
    """一题。kind: single / scale（单选但有顺序，带分数）/ multi / matrix / number / text"""

    def __init__(self, title, kind, cols, raw):
        self.title, self.kind, self.cols, self.raw = title, kind, cols, raw
        self.options, self.scores, self.items = [], {}, []

    def __repr__(self):
        return f"Q({self.title!r}, {self.kind}, {self.cols})"


class Survey:
    def __init__(self, path, names, rows):
        self.path, self.names, self.rows = path, names, rows
        self.meta, self.private, self.qs = [], [], []
        self.keep = list(range(len(rows)))

    def col_values(self, i, rows=None):
        rs = self.rows if rows is None else rows
        return [r[i] for r in rs]

    def find(self, ref):
        ref = ref.strip()
        m = re.fullmatch(r"[#Qq第]?(\d+)题?", ref)
        if m and 1 <= int(m[1]) <= len(self.qs):
            return self.qs[int(m[1]) - 1]
        r = ref.replace(" ", "").lower()
        for q in self.qs:
            if q.title.replace(" ", "").lower() == r:
                return q
        hit = [q for q in self.qs if r in q.title.replace(" ", "").lower() or
               any(r == self.names[c].replace(" ", "").lower() for c in q.cols)]
        if len(hit) == 1:
            return hit[0]
        if hit:
            raise hk.UserError(f"「{ref}」对得上好几题：{'；'.join(q.title for q in hit[:5])}，写全题目或用题号（Q3）")
        raise hk.UserError(f"没有「{ref}」这一题，用 vars 命令看题号和题目")


def read_rows(f, sheet=None):
    ext = f.suffix.lower()
    if ext == ".xls":
        raise hk.UserError("老版 .xls 请用 Excel 或 WPS 另存为 .xlsx 再来")
    if ext == ".sav":
        raise hk.UserError("SPSS 的 .sav 请先「文件 → 导出 → Excel」存成 xlsx（值标签选「导出值标签」）再来")
    if ext in (".xlsx", ".xlsm"):
        from openpyxl import load_workbook
        wb = load_workbook(f, read_only=True, data_only=True)
        if sheet and sheet not in wb.sheetnames:
            raise hk.UserError(f"没有工作表「{sheet}」，有：{'、'.join(wb.sheetnames)}")
        ws = wb[sheet] if sheet else wb.worksheets[0]
        return [list(r) for r in ws.iter_rows(values_only=True)]
    raw = f.read_bytes()
    for enc in ("utf-8-sig", "gb18030"):
        try:
            t = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    else:
        raise hk.UserError("文件编码认不出，请另存为 UTF-8 的 CSV 或 xlsx")
    dialect = "excel-tab" if ext == ".tsv" or t[:2000].count("\t") > t[:2000].count(",") else "excel"
    return [list(r) for r in csv.reader(io.StringIO(t), dialect)]


GROUP = re.compile(r"^(.+?)\s*(?:[:：—_]|-(?=\D)|[（(](?=[^（()）]+[)）]\s*$))\s*([^:：—_]+?)[)）]?\s*$")


NUMBERED = re.compile(r"^(.+?)\s*[（(]\d{1,2}[)）]\s*(\S.*)$")


def split_group(name):
    m = NUMBERED.match(str(name)) or GROUP.match(str(name))
    if not m:
        return None
    pre, suf = m.group(1).strip(), m.group(2).strip()
    if not pre or not suf or len(suf) > 40 or TAG.fullmatch(f"({suf})"):
        return None
    return pre, suf


def classify(sv):
    names, n = sv.names, len(sv.rows)
    used, i = set(), 0
    while i < len(names):
        name = names[i]
        key = re.sub(r"[\s：:]", "", str(name)).lower()
        if META.match(key):
            sv.meta.append(i)
            i += 1
            continue
        if PRIVATE.search(key) and len(key) <= 12:
            sv.private.append(i)
            i += 1
            continue
        g = split_group(name)
        if g:
            j = i + 1
            while j < len(names) and (split_group(names[j]) or ("",))[0] == g[0]:
                j += 1
            if j - i >= 2:
                q = group_question(sv, g[0], list(range(i, j)))
                if q:
                    sv.qs.append(q)
                    i = j
                    continue
        q = single_question(sv, i)
        if q:
            sv.qs.append(q)
        i += 1


def group_question(sv, prefix, cols):
    vals = [v for c in cols for v in sv.col_values(c) if not is_missing(v)]
    if not vals:
        return None
    title = clean_title(prefix)
    sufs = [split_group(sv.names[c])[1] for c in cols]
    binary = {"0", "1", "√", "✓", "是", "否", "选中", "未选中", "true", "false"}
    if all(text(v).lower() in binary for v in vals):
        q = Q(title, "multi", cols, None)
        q.options = sufs
        q.chosen = lambda v: text(v).lower() in ("1", "√", "✓", "是", "选中", "true")
        return q
    nums = [to_num(v) for v in vals]
    scored = [likert(text(v)) for v in vals]
    if all(x is not None for x in nums) or sum(s is not None for s in scored) >= .9 * len(vals):
        q = Q(title, "matrix", cols, None)
        q.items = sufs
        q.score = (lambda v: to_num(v)) if all(x is not None for x in nums) else (lambda v: likert(text(v)))
        q.top = max(x for x in (q.score(v) for v in vals) if x is not None)
        return q
    uniq = {text(v) for v in vals}
    if all(text(v) in (s, f"{s}") or strip_opt(text(v)) == strip_opt(s) for c, s in zip(cols, sufs)
           for v in sv.col_values(c) if not is_missing(v)) or len(uniq) <= len(cols) + 1:
        q = Q(title, "multi", cols, None)
        q.options = sufs if not all(re.fullmatch(r"\d+", s) for s in sufs) else [
            Counter(text(v) for v in sv.col_values(c) if not is_missing(v)).most_common(1)[0][0]
            if any(not is_missing(v) for v in sv.col_values(c)) else s for c, s in zip(cols, sufs)]
        q.chosen = lambda v: not is_missing(v) and text(v) not in ("0", "否", "未选中")
        return q
    return None


def single_question(sv, i):
    raw = sv.col_values(i)
    vals = [v for v in raw if not is_missing(v)]
    title = clean_title(sv.names[i])
    hint = next((k for k, rx in HINT if rx.search(str(sv.names[i]))), None)
    if not vals:
        return None
    tv = [text(v) for v in vals]
    sep = sum(bool(SEP.search(t)) for t in tv)
    sep2 = sum(bool(SEP2.search(t)) and all(len(p) <= 25 for p in SEP2.split(t)) for t in tv)
    if hint == "multi" or sep >= .1 * len(tv) or (sep2 >= .3 * len(tv) and hint != "text"):
        rx = SEP if sep or hint == "multi" and not sep2 else SEP2
        if hint == "multi" and not sep and not sep2:
            rx = re.compile(r"\s*[,，、]\s*")
        q = Q(title, "multi", [i], raw)
        cnt = Counter(p for t in tv for p in rx.split(t) if p)
        q.options = order_options(list(cnt), cnt)
        q.split = rx
        return q
    nums = [to_num(v) for v in vals]
    cnt = Counter(tv)
    if all(x is not None for x in nums):
        u = set(nums)
        if len(u) <= 11 and all(float(x).is_integer() for x in u) and min(u) >= 0 and max(u) <= 10 and len(vals) >= 2 * len(u):
            q = Q(title, "scale", [i], raw)
            q.options = sorted(cnt, key=lambda o: float(o))
            q.scores = {o: float(o) for o in q.options}
            q.top = max(u)
            q.numeric = True
            return q
        q = Q(title, "number", [i], raw)
        return q
    sc = {t: likert(t) for t in cnt}
    if sum(cnt[t] for t in cnt if sc[t] is not None) >= .9 * len(tv) and len({s for s in sc.values() if s}) >= 3:
        q = Q(title, "scale", [i], raw)
        q.scores = {t: s for t, s in sc.items() if s is not None}
        q.options = order_options(list(cnt), cnt, q.scores) if all(sc.values()) else \
            sorted([o for o in cnt if sc[o]], key=lambda o: sc[o]) + [o for o in cnt if not sc[o]]
        q.top = 5
        q.numeric = False
        return q
    if hint == "text" or (len(cnt) > 25 and len(cnt) > .4 * len(tv)) or \
            (len(cnt) > .6 * len(tv) and len(tv) >= 10) or sum(len(t) for t in tv) / len(tv) > 30:
        return Q(title, "text", [i], raw)
    q = Q(title, "single", [i], raw)
    q.options = order_options(list(cnt), cnt)
    return q


def load(path, sheet=None, header=1):
    f = hk.need_file(path, ".xlsx", ".xlsm", ".csv", ".txt", ".tsv", ".xls", ".sav")
    rows = read_rows(f, sheet)
    rows = [r for r in rows if any(not is_missing(v) for v in r)]
    if header > 1:
        rows = rows[header - 1:]
    if len(rows) < 3:
        raise hk.UserError("数据太少：第一行是题目，下面每行一份答卷")
    names, seen = [], Counter()
    for k, h in enumerate(rows[0]):
        nm = text(h) if not is_missing(h) else f"第{k + 1}列"
        seen[nm] += 1
        names.append(nm if seen[nm] == 1 else f"{nm}_{seen[nm]}")
    w = len(names)
    body = [(r + [None] * w)[:w] for r in rows[1:]]
    sv = Survey(Path(f), names, body)
    classify(sv)
    if not sv.qs:
        raise hk.UserError("没认出题目：第一行要是题目，下面每行一份答卷（问卷星选「按选项文本」导出）")
    return sv


# ---------- 数据质量 ----------
def seconds(v):
    if v is None:
        return None
    n = to_num(v)
    if n is not None:
        return n
    s, tot, hit = str(v), 0, False
    for num, unit in re.findall(r"(\d+(?:\.\d+)?)\s*(小时|时|分钟|分|秒)", s):
        tot += float(num) * {"小时": 3600, "时": 3600, "分钟": 60, "分": 60, "秒": 1}[unit]
        hit = True
    return tot if hit else None


def quality(sv, min_sec=None):
    """返回 {行号: [原因]}；行号从 0 算（第一份答卷）"""
    bad = OrderedDict()
    dur = next((i for i in sv.meta if DUR_COL.match(re.sub(r"[\s：:]", "", sv.names[i]))), None)
    if dur is not None:
        secs = [seconds(v) for v in sv.col_values(dur)]
        ok = sorted(s for s in secs if s)
        if ok:
            med = ok[len(ok) // 2]
            lim = min_sec if min_sec is not None else max(15, med / 3)
            for r, s in enumerate(secs):
                if s is not None and s < lim:
                    bad.setdefault(r, []).append(f"用时 {s:g} 秒，太快（少于 {lim:.0f} 秒）")
    grid = [q for q in sv.qs if q.kind == "matrix"] + [q for q in sv.qs if q.kind == "scale"]
    cols = [c for q in grid for c in q.cols]
    if len(cols) >= 6:
        for r, row in enumerate(sv.rows):
            vs = [text(row[c]) for c in cols if not is_missing(row[c])]
            if len(vs) >= 6 and len(set(vs)) == 1:
                bad.setdefault(r, []).append(f"{len(vs)} 道打分题全选「{vs[0]}」")
    answered = [q for q in sv.qs if q.kind != "text"]
    for r, row in enumerate(sv.rows):
        miss = sum(all(is_missing(row[c]) for c in q.cols) for q in answered)
        if answered and miss > .5 * len(answered):
            bad.setdefault(r, []).append(f"{miss}/{len(answered)} 题没答")
    return bad


def dup_ip(sv):
    ip = next((i for i in sv.meta if IP_COL.match(re.sub(r"[\s：:]", "", sv.names[i]))), None)
    if ip is None:
        return {}
    c = Counter(re.sub(r"\(.*", "", text(v)).strip() for v in sv.col_values(ip) if not is_missing(v))
    return {k: v for k, v in c.items() if v >= 3}


def time_range(sv):
    tc = next((i for i in sv.meta if TIME_COL.match(re.sub(r"[\s：:]", "", sv.names[i]))), None)
    if tc is None:
        return None
    vals = []
    for v in sv.col_values(tc, [sv.rows[r] for r in sv.keep]):
        if hasattr(v, "strftime"):
            vals.append(v.strftime("%Y-%m-%d"))
        elif not is_missing(v):
            m = re.match(r"(\d{4})[-/年.](\d{1,2})[-/月.](\d{1,2})", str(v))
            if m:
                vals.append(f"{m[1]}-{int(m[2]):02d}-{int(m[3]):02d}")
    return (min(vals), max(vals)) if vals else None
