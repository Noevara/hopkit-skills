"""scan：按时间范围筛材料、编出处号、找上一期周报并逐条对照它的计划。"""

from __future__ import annotations

import datetime as dt
import hashlib
import re
import unicodedata
from pathlib import Path

from wr_read import UserError, Doc, load_doc, iter_files, dates_in

# ---------------------------------------------------------------- 类型与结构

TYPES = {
    "周报": {"名": "周报", "期": "本周", "下期": "下周",
             "节": ["本周完成", "进行中", "遇到的问题与需要的帮助", "下周计划", "上期计划完成情况"]},
    "月报": {"名": "月报", "期": "本月", "下期": "下月",
             "节": ["本月完成", "进行中", "遇到的问题与需要的帮助", "下月计划", "上期计划完成情况"]},
    "学生年终总结": {"名": "年终总结", "期": "本年度", "下期": "来年",
                 "节": ["科研进展", "课程学习", "论文发表与投稿", "学术活动", "不足与来年计划"]},
    "教师年终总结": {"名": "年终总结", "期": "本年度", "下期": "来年",
                 "节": ["教学", "科研", "社会服务", "不足与来年计划"]},
}
ALIASES = {"周报": "周报", "周总结": "周报", "组会汇报": "周报", "双周报": "周报", "月报": "月报", "月总结": "月报",
           "年终总结": "学生年终总结", "年度总结": "学生年终总结", "学生年终总结": "学生年终总结", "学生": "学生年终总结",
           "教师年终总结": "教师年终总结", "述职": "教师年终总结", "述职报告": "教师年终总结", "教师": "教师年终总结"}
PLAN_SECTIONS = {"下周计划", "下月计划", "不足与来年计划"}
REVIEW_SECTION = "上期计划完成情况"
DRAFT_NAME = {"周报": "周报草稿.md", "月报": "月报草稿.md", "年终总结": "年终总结草稿.md"}


def norm_type(t: str | None) -> str:
    if not t:
        return "周报"
    t = t.strip()
    if t not in ALIASES:
        raise UserError(f"不认识「{t}」这种类型。能写的有：周报、月报、年终总结（学生）、年终总结（教师）。请告诉 Codex 要写哪一种")
    return ALIASES[t]


# ---------------------------------------------------------------- 时间范围

_DT = r"(?:(\d{4})\s*[-/.年]\s*)?(\d{1,2})\s*[-/.月]\s*(\d{1,2})\s*[日号]?"
_RANGE = re.compile(rf"\s*{_DT}\s*(?:~|～|至|到|—+|–|-|－|,|，)\s*{_DT}\s*")
_MONTH = re.compile(r"\s*(\d{4})\s*[-/.年]\s*(\d{1,2})\s*月?(?:份)?\s*")
_YEAR = re.compile(r"\s*(\d{4})\s*年?(?:度)?\s*")


def parse_range(s: str, today: dt.date) -> tuple[dt.date, dt.date]:
    s = unicodedata.normalize("NFKC", s or "").strip()
    bad = UserError(f"看不懂时间范围「{s}」。请告诉 Codex 起止日期，例如「9月28日到10月9日」「2026年9月」「2026年」")
    m = _RANGE.fullmatch(s)
    try:
        if m:
            y1 = int(m[1]) if m[1] else today.year
            a = dt.date(y1, int(m[2]), int(m[3]))
            if not m[1] and a > today:
                a = a.replace(year=a.year - 1)
            y2 = int(m[4]) if m[4] else a.year
            b = dt.date(y2, int(m[5]), int(m[6]))
            if not m[4] and b < a:
                b = b.replace(year=b.year + 1)
        elif _MONTH.fullmatch(s):
            mm = _MONTH.fullmatch(s)
            a = dt.date(int(mm[1]), int(mm[2]), 1)
            b = (a.replace(day=28) + dt.timedelta(days=4)).replace(day=1) - dt.timedelta(days=1)
        elif _YEAR.fullmatch(s):
            y = int(_YEAR.fullmatch(s)[1])
            a, b = dt.date(y, 1, 1), dt.date(y, 12, 31)
        else:
            raise bad
    except ValueError:
        raise bad
    if b < a:
        raise UserError(f"时间范围「{s}」的结束日期早于开始日期，请告诉 Codex 正确的起止日期")
    return a, b


def fmt_day(d: dt.date) -> str:
    return f"{d.year}年{d.month}月{d.day}日"


def fmt_range(a: dt.date, b: dt.date) -> str:
    if a.year == b.year:
        return f"{a.year}年{a.month}月{a.day}日—{b.month}月{b.day}日"
    return f"{fmt_day(a)}—{fmt_day(b)}"


# ---------------------------------------------------------------- 上一期汇报

_REPORT_NAME = re.compile(r"周报|月报|汇报|工作总结|年终总结|年度总结|述职|进展报告|weekly|monthly", re.I)
_PLAN_HEAD = re.compile(r"(下周|下月|下阶段|下一阶段|下一步|来年|明年|新学期|下学期|下一年度?|下期)(?:的)?(?:工作)?(?:计划|安排|打算|目标)")
_HEADING = re.compile(r"^(?:#+\s*|[一二三四五六七八九十]+\s*[、.．]|第[一二三四五六七八九十]+部分)")
_LIST = re.compile(r"^\s*(?:[-*•·]\s*|\(?\d{1,2}\s*[)）.、．]\s*|[（(]\s*\d{1,2}\s*[)）]\s*|[①-⑳]\s*|[\[【]\s*\d{1,2}\s*[\]】]\s*)")


def is_report(doc: Doc) -> bool:
    return bool(_REPORT_NAME.search(Path(doc.rel).stem) or _REPORT_NAME.search(doc.title[:40]))


def report_period(doc: Doc, year: int) -> tuple[dt.date, dt.date, str]:
    head = [u for u in doc.units[:3] if u.kind == "正文"]
    ds = []
    for u in head:
        ds += dates_in(u.text, year)
    ds += dates_in(Path(doc.rel).stem.replace("-", "/").replace("_", " "), year) if not ds else []
    if ds:
        return min(ds), max(ds), "标题里的日期"
    d = doc.mtime.date()
    return d, d, "文件修改时间"


def extract_plans(doc: Doc) -> list[dict]:
    units = doc.units
    plans = []
    for i, u in enumerate(units):
        t = _HEADING.sub("", u.text).strip()
        m = _PLAN_HEAD.search(t)
        if not m or u.kind not in ("正文", "表格行") or len(re.sub(r"[：:].*$", "", t)) > 20:
            continue
        rest = re.split(r"[：:]", t, 1)
        items = []
        if len(rest) == 2 and rest[1].strip():
            items += [(u, x) for x in re.split(r"[；;]", rest[1]) if x.strip()]
        for v in units[i + 1:]:
            if v.kind not in ("正文", "表格行"):
                continue
            txt = v.text.strip()
            if _HEADING.match(txt) and not _LIST.match(txt):
                break
            if not _LIST.match(txt) and len(txt) <= 12 and not re.search(r"[，。；,;]", txt):
                break
            items.append((v, _LIST.sub("", txt).strip()))
        for v, x in items:
            x = x.strip().rstrip("；;。")
            if x:
                plans.append({"unit": v, "计划": x})
        if plans:
            break
    return plans


# ---------------------------------------------------------------- 找计划的证据

STOP = ["完成后", "完成", "继续", "推进", "开始", "进行", "全部", "至少", "争取", "尽量", "初步", "一遍", "一下", "重点",
        "部分", "相关", "工作", "下周", "本周", "下月", "本月", "计划", "情况", "以及", "然后", "之后", "并且", "同时",
        "主要", "进一步", "左右", "前后", "之前", "以后", "中旬", "上旬", "下旬", "月底", "月初", "大概", "需要", "可以",
        "能够", "已经", "过一", "做好", "搞定", "安排"]
_SEP = re.compile(r"[的与和及并按把对在将从给向跟让被为了、，。；：:,.;!?！？（）()\[\]【】“”\"'《》<>\s\-–—~～/|]+")
_CJK = re.compile(r"[㐀-鿿]+")
_ASCII = re.compile(r"[A-Za-z][A-Za-z]*\s?\d+(?:\.\d+)?|[A-Za-z]{2,}")
_CODE_RANGE = re.compile(r"\b([A-Za-z]+)(\d+)\s*[–—~～\-至到]\s*(?:\1)?(\d+)\b")
_CHAPTER = re.compile(r"第\s*([一二三四五六七八九十\d]+)\s*章")
CN_DIGIT = {"零": 0, "一": 1, "二": 2, "两": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9}

DONE = re.compile(r"已完成|完成了|已经完成|全部完成|做完|写完|改完|测完|读完|整理完|转录完|弄完|搞定|定稿|已提交|已经提交|提交了|"
                  r"已发|已经发|发给|发您|发过去|交了|已交|收尾|完毕|done|finished|completed", re.I)
UNDONE = re.compile(r"还没|尚未|没有完成|未完成|未完|没完|没写完|没做完|没读完|没改完|一半|待补|待完善|卡住|卡在|还差|还剩|"
                    r"还要再|TODO|进行中|在写|在改|正在|读到|写到|做到", re.I)
INTENT = re.compile(r"应该|应当|应按|应在|应把|需要|打算|计划|准备|待办|下周|下次|记得|争取|要在|要把|要做|要按|要改|要约|"
                    r"别忘|还要|希望|建议|先把|尽快|抓紧|赶紧|务必|一定要")
_CLAUSE = re.compile(r"[，。；！？,;!?\n]+")


def cue_of(text: str) -> str:
    """按分句看线索：还没做完 > 说已完成 > 只是提到 > 相关。「先把……做完」这种完成词前面有打算词的，算只是提到。"""
    cues = set()
    for c in _CLAUSE.split(text):
        if UNDONE.search(c):
            cues.add("还没做完")
            continue
        d, i = DONE.search(c), INTENT.search(c)
        if d and not (i and i.start() < d.start()):
            cues.add("说已完成")
        elif d or i:
            cues.add("只是提到")
    for k in ("还没做完", "说已完成", "只是提到"):
        if k in cues:
            return k
    return "相关"


def cn_int(s: str) -> int | None:
    if s.isdigit():
        return int(s)
    if not s or any(c not in CN_DIGIT and c != "十" for c in s):
        return None
    if "十" not in s:
        return CN_DIGIT[s] if len(s) == 1 else None
    a, _, b = s.partition("十")
    if len(a) > 1 or len(b) > 1:
        return None
    return (CN_DIGIT.get(a, 1) if a else 1) * 10 + (CN_DIGIT.get(b, 0) if b else 0)


def ascii_tokens(text: str) -> set[str]:
    t = unicodedata.normalize("NFKC", text)
    out = {m.group().lower().replace(" ", "") for m in _ASCII.finditer(t)}
    for m in _CODE_RANGE.finditer(t):
        a, b = int(m[2]), int(m[3])
        if 0 < b - a <= 30:
            w = len(m[2])
            out |= {f"{m[1].lower()}{str(k).zfill(w)}" for k in range(a, b + 1)}
    for m in _CHAPTER.finditer(t):
        n = cn_int(m[1])
        if n is not None:
            out.add(f"chapter{n}")
    out |= {f"chapter{m[1]}" for m in re.finditer(r"\bch(?:apter)?[\s_]?(\d+)\b", t, re.I)}
    return {x for x in out if len(x) >= 2 and not x.isdigit()}


def bigrams(text: str, stop: bool) -> set[str]:
    t = unicodedata.normalize("NFKC", text)
    if stop:
        for w in STOP:
            t = t.replace(w, " ")
    out = set()
    for chunk in _SEP.split(t):
        for run in _CJK.findall(chunk):
            out |= {run[i:i + 2] for i in range(len(run) - 1)}
    return out


class Terms:
    def __init__(self, plan: str):
        core = re.sub(r"[（(][^）)]*[）)]", " ", plan) if len(plan) > 25 else plan
        self.ascii = ascii_tokens(plan)
        self.bi = bigrams(core, stop=True)
        self.nums = {int(x) for x in re.findall(r"(?<![\d.])(\d+)(?![\d.])", unicodedata.normalize("NFKC", plan)) if 1 < int(x) < 100000}

    def score(self, text: str) -> int:
        a = ascii_tokens(text)
        b = bigrams(text, stop=False)
        return 2 * len(self.ascii & a) + len(self.bi & b)


def judge_plan(plan: str, docs: list[Doc], ids: dict) -> dict:
    """在期内材料里为一条计划找证据。返回初判和依据。"""
    terms = Terms(plan)
    hits = []  # (编号, 线索, 分数, 日期)
    for d in docs:
        fscore = terms.score(Path(d.rel).stem.replace("_", " "))
        product = d.kind in ("表格", "Word") and fscore >= 2
        best_file = None
        for u in d.units:
            sc = terms.score(u.text)
            if sc >= 3:
                day = max(u.dates) if u.dates else d.mtime.date()
                hits.append((ids[id(u)], cue_of(u.text), sc, day))
            if product and best_file is None:
                best_file = u
        if product and best_file is not None:
            cue = "相关"
            if d.kind == "表格" and terms.nums:
                m = re.search(r"共 (\d+) 行数据", best_file.text)
                if m and int(m[1]) in terms.nums:
                    cue = "行数与计划一致"
            elif d.kind == "Word" and d.revisions:
                cue = "草稿有修订痕迹"
            if not any(h[0] == ids[id(best_file)] for h in hits):
                hits.append((ids[id(best_file)], cue, 3 + fscore, d.mtime.date()))
            else:
                hits = [(i, cue if i == ids[id(best_file)] and c == "相关" else c, s, t) for i, c, s, t in hits]
    hits.sort(key=lambda h: (-h[2], h[0]))
    progress = [h for h in hits if h[1] != "只是提到"]
    mention = [h for h in hits if h[1] == "只是提到"]
    cue_hits = [h for h in progress if h[1] in ("还没做完", "说已完成", "行数与计划一致")]
    if cue_hits:
        latest = max(cue_hits, key=lambda h: (h[3], h[1] != "还没做完"))
        undone = [h for h in cue_hits if h[1] == "还没做完"]
        if latest[1] != "还没做完" and not [h for h in undone if h[3] >= latest[3]]:
            verdict = "完成"
        else:
            verdict = "有进展"
    elif progress:
        verdict = "有进展"
    else:
        verdict = "没找到对应材料"
    return {"初判": verdict, "需本人确认": verdict == "没找到对应材料",
            "依据": [{"出处": h[0], "线索": h[1]} for h in progress[:6]],
            "相关提及": [{"出处": h[0], "线索": "只是提到（打算、提醒），不是做了的证据"} for h in mention[:4]]}


# ---------------------------------------------------------------- 扫描

def md5_of(p: Path) -> str:
    try:
        return hashlib.md5(p.read_bytes()).hexdigest()
    except OSError:
        return "打不开"


def scan(folder: Path, rng: str | None, typ: str, today: dt.date, skip: list[Path]) -> dict:
    if not folder.exists():
        raise UserError(f"找不到材料文件夹「{folder}」。请告诉 Codex 材料放在哪个文件夹")
    if folder.is_file():
        raise UserError(f"「{folder.name}」是一个文件，不是文件夹。请把这段时间的材料放进一个文件夹，再告诉 Codex 文件夹的位置")
    files = iter_files(folder, skip)
    if not files:
        raise UserError(f"材料文件夹「{folder.name}」是空的。请把这段时间的实验记录、笔记、Word 草稿、聊天记录、上一期周报放进去")
    year = today.year
    if rng:
        a, b = parse_range(rng, today)
        year = b.year
    docs = [load_doc(f, folder, year) for f in files]
    readable = [d for d in docs if d.readable and d.units]
    if not readable:
        why = "；".join(f"{d.rel}：{d.note}" for d in docs[:6])
        raise UserError(f"材料文件夹里没有能读的文件。{why}")

    reports = [d for d in readable if is_report(d)]
    periods = {d.rel: report_period(d, year) for d in reports}
    how = "你给的时间范围"
    if not rng:
        before = [d for d in reports if periods[d.rel][1] < today]
        if typ == "周报" and before:
            last = max(before, key=lambda d: (periods[d.rel][1], d.mtime))
            a, b = periods[last.rel][1] + dt.timedelta(days=1), today
            how = f"没有指定时间范围，按上一期汇报（{last.rel}）之后到今天算"
        elif typ == "周报":
            a, b = today - dt.timedelta(days=6), today
            how = "没有指定时间范围，按最近 7 天算"
        elif typ == "月报":
            a, b = today.replace(day=1), today
            how = "没有指定时间范围，按本月 1 日到今天算"
        else:
            a, b = today.replace(month=1, day=1), today
            how = "没有指定时间范围，按今年 1 月 1 日到今天算"

    # 上一期：标题日期在范围开始之前、最近的一份汇报
    prev = None
    cands = [d for d in reports if periods[d.rel][1] < a]
    if cands:
        prev = max(cands, key=lambda d: (periods[d.rel][1], d.mtime))

    def in_range(d: Doc) -> tuple[bool, str]:
        md = d.mtime.date()
        ds = sorted({x for x in d.all_dates()})
        inside = [x for x in ds if a <= x <= b]
        if inside:
            return True, f"文中日期 {inside[0].month}/{inside[0].day}" + (f"–{inside[-1].month}/{inside[-1].day}" if len(inside) > 1 else "")
        if a <= md <= b:
            return True, "修改时间在范围内"
        if ds:
            return False, f"文中日期 {ds[0].isoformat()}" + (f" 至 {ds[-1].isoformat()}" if len(ds) > 1 else "") + "，修改时间 " + md.isoformat()
        return False, "修改时间 " + md.isoformat()

    status = {}
    for d in docs:
        ok, why = in_range(d)
        status[d.rel] = ("期内" if ok else "范围外", why)
    if prev:
        status[prev.rel] = ("上一期汇报", f"汇报时间到 {periods[prev.rel][1].isoformat()}（{periods[prev.rel][2]}）")
    inside = [d for d in readable if status[d.rel][0] == "期内"]
    if not inside:
        lst = "；".join(f"{d.rel}（{status[d.rel][1]}）" for d in docs[:8])
        raise UserError(f"{fmt_range(a, b)} 这段时间里没有找到材料（按文件修改时间和文中日期判断）。现有文件：{lst}。"
                        "请确认时间范围对不对，或者把这段时间的材料放进文件夹，再告诉 Codex")
    # 范围外、但期内材料提到了文件名的，也列进来
    alltext = "\n".join(u.text for d in inside for u in d.units)
    for d in readable:
        if status[d.rel][0] == "范围外":
            stem = Path(d.rel).stem
            if len(stem) >= 3 and stem in alltext:
                status[d.rel] = ("范围外但被提到", status[d.rel][1] + "；期内材料提到了这个文件")

    order = inside + ([prev] if prev else []) + [d for d in readable if status[d.rel][0] == "范围外但被提到"]
    ids, units = {}, []
    n = 0
    for d in order:
        for u in d.units:
            n += 1
            sid = f"S{n}"
            ids[id(u)] = sid
            units.append({"编号": sid, "文件": d.rel, "位置": u.loc, "类别": u.kind, "范围": status[d.rel][0], "文本": u.text,
                          "日期": sorted({x.isoformat() for x in u.dates})})

    plans = []
    if prev:
        for i, p in enumerate(extract_plans(prev), 1):
            j = judge_plan(p["计划"], inside, ids)
            plans.append({"编号": f"P{i}", "计划": p["计划"], "出处": ids[id(p["unit"])], **j})

    file_rows = []
    for d in docs:
        sids = [ids[id(u)] for u in d.units if id(u) in ids]
        file_rows.append({"文件": d.rel, "类型": d.kind, "修改时间": d.mtime.strftime("%Y-%m-%d %H:%M"),
                          "范围": status[d.rel][0], "判断依据": status[d.rel][1], "能读": d.readable and bool(d.units),
                          "说明": d.note, "修订": d.revisions, "出处": f"{sids[0]}–{sids[-1]}" if len(sids) > 1 else (sids[0] if sids else "")})
    T = TYPES[typ]
    return {"版本": 1, "类型": typ, "名称": T["名"], "结构": T["节"],
            "时间范围": {"起": a.isoformat(), "止": b.isoformat(), "写法": fmt_range(a, b), "说明": how},
            "材料文件夹": str(folder), "生成时间": dt.datetime.now().strftime("%Y-%m-%d %H:%M"),
            "文件": file_rows, "素材": units,
            "上期": ({"文件": prev.rel, "时间到": periods[prev.rel][1].isoformat(), "计划": plans} if prev else None),
            "原材料指纹": {d.rel: md5_of(d.path) for d in docs}}
