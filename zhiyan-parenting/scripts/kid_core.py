"""育儿记录与活动：月龄、百分位、接种和体检日期、排活动、入园入学年份。只算数，不读写用户文件。

数字都由这里算：AI 只照 kid_tool.py 写出来的 .md 说，不自己估。
"""
from __future__ import annotations

import calendar
import datetime as _dt
import hashlib
import json
import random
import re
from dataclasses import dataclass, field
from functools import lru_cache
from pathlib import Path

ASSETS = Path(__file__).resolve().parent.parent / "assets"
MONTH_DAYS = 30.4375
LINES = ("P3", "P10", "P25", "P50", "P75", "P90", "P97")
BANDS = ("低于 P3", "P3～P10 之间", "P10～P25 之间", "P25～P50 之间", "P50～P75 之间", "P75～P90 之间", "P90～P97 之间", "P97 及以上")
ASK_DOCTOR = "下次儿保时带上这张图问医生"
WEEK = "一二三四五六日"


class UserError(Exception):
    pass


@lru_cache(None)
def asset(name: str) -> dict:
    return json.loads((ASSETS / name).read_text(encoding="utf-8"))

# ---------------------------------------------------------------- 日期和月龄


def add_months(d: _dt.date, n: int) -> _dt.date:
    """出生日期加整月；那个月没有这一天的（1 月 31 日加 1 个月），顺延到下个月 1 日。"""
    y, m = divmod(d.month - 1 + n, 12)
    y, m = d.year + y, m + 1
    last = calendar.monthrange(y, m)[1]
    if d.day > last:
        return _dt.date(y, m, last) + _dt.timedelta(1)
    return _dt.date(y, m, d.day)


def age_ymd(birth: _dt.date, d: _dt.date) -> tuple[int, int]:
    """满了几个月、再多几天（按日历月）。"""
    months = (d.year - birth.year) * 12 + d.month - birth.month
    while months > 0 and add_months(birth, months) > d:
        months -= 1
    return months, (d - add_months(birth, months)).days


def age_text(birth: _dt.date, d: _dt.date) -> str:
    if d < birth:
        return "还没出生"
    m, days = age_ymd(birth, d)
    if m == 0:
        return f"{days} 天"
    if m < 12:
        return f"{m} 个月" + (f" {days} 天" if days else "")
    y, mm = divmod(m, 12)
    return f"{y} 岁" + (f" {mm} 个月" if mm else "")


def parse_weeks(v) -> int | None:
    """出生孕周「34」「34+3」「34周3天」→ 孕龄天数。"""
    if v in (None, ""):
        return None
    m = re.fullmatch(r"\s*(\d{2})\s*(?:周)?\s*(?:[+＋]\s*(\d)\s*(?:天)?)?\s*", str(v))
    if not m or not 22 <= int(m[1]) <= 44 or int(m[2] or 0) > 6:
        raise UserError(f"出生孕周「{v}」看不懂，写成 34 或 34+3（22～44 周）")
    return int(m[1]) * 7 + int(m[2] or 0)


@dataclass
class Kid:
    name: str
    birth: _dt.date
    sex: str
    ga_days: int | None = None  # 出生孕龄（天），足月的可以不写
    extra: dict = field(default_factory=dict)

    @property
    def preterm(self) -> bool:
        return self.ga_days is not None and self.ga_days < 37 * 7

    def growth_age(self, d: _dt.date) -> tuple[float | None, bool]:
        """生长对照用的月龄：早产的 2 岁前按矫正月龄。返回 (月龄, 是否矫正)；还没到预产期的返回 None。"""
        days = (d - self.birth).days
        if self.preterm and days < 2 * 365.25:
            days -= 280 - self.ga_days
            if days < 0:
                return None, True
            return days / MONTH_DAYS, True
        return days / MONTH_DAYS, False

    def activity_months(self, d: _dt.date) -> int:
        m, corrected = self.growth_age(d)
        return max(0, int(m or 0))

# ---------------------------------------------------------------- 生长标准


@dataclass
class Ref:
    kind: str           # weight height head wfl wfh bmi
    x: float
    lines: list[float]  # P3..P97


def _interp(rows, x):
    for a, b in zip(rows, rows[1:]):
        if a[0] <= x <= b[0]:
            t = 0 if b[0] == a[0] else (x - a[0]) / (b[0] - a[0])
            return [a[i] + (b[i] - a[i]) * t for i in range(1, 8)]
    return None


def ref_at(kind: str, sex: str, x: float, months: float | None = None) -> list[float] | None:
    """标准表在 x 处的 7 条百分位线（P3..P97），线性插值。超出表的范围返回 None。
    kind=weight/height/head/bmi 时 x 是月龄；wfl/wfh 时 x 是厘米。
    身长（身高）和 BMI 表的 24 月龄那一行起是站着量的身高，2 岁前只用 0～23 月龄的行，23～24 月龄按 22→23 的斜率外推。"""
    rows = asset("growth_std.json")["tables"]["A"][kind][sex]["rows"]
    if kind in ("height", "bmi"):
        if x < 24:
            rows = [r for r in rows if r[0] < 24]
            a, b = rows[-2], rows[-1]
            rows = rows + [[24.0] + [b[i] + (b[i] - a[i]) for i in range(1, 8)]]
        else:
            rows = [r for r in rows if r[0] >= 24]
    if x < rows[0][0] - 1e-9 or x > rows[-1][0] + 1e-9:
        return None
    return _interp(rows, min(max(x, rows[0][0]), rows[-1][0]))


def band_of(v: float, lines: list[float]) -> int:
    return sum(1 for r in lines if v >= r)


def crossed(b1: int, b2: int) -> list[str]:
    lo, hi = sorted((b1, b2))
    return list(LINES[lo:hi])


METRICS = (  # (键, 名称, 单位)
    ("weight", "体重", "kg"),
    ("height", "身长/身高", "cm"),
    ("head", "头围", "cm"),
    ("wfh", "身长/身高别体重", "kg"),
    ("bmi", "BMI", "kg/m²"),
)


def height_name(months: float) -> str:
    return "身长" if months < 24 else "身高"


@dataclass
class Point:
    date: _dt.date
    metric: str
    value: float
    months: float | None
    corrected: bool
    band: int | None = None
    lines: list[float] | None = None
    note: str = ""          # 超出范围等
    flags: list[str] = field(default_factory=list)
    cross: list[str] = field(default_factory=list)
    prev: _dt.date | None = None
    x: float | None = None  # 图上的横坐标（月龄，身长别体重是厘米）


def evaluate(kid: Kid, records: list[dict]) -> dict[str, list[Point]]:
    """每次测量的百分位区间、和上次比跨过几条线。records 已按日期排好。"""
    out: dict[str, list[Point]] = {k: [] for k, _, _ in METRICS}
    for r in records:
        d = _dt.date.fromisoformat(r["date"])
        m, corr = kid.growth_age(d)
        vals = {"weight": r.get("weight"), "height": r.get("height"), "head": r.get("head")}
        if r.get("weight") and r.get("height"):
            vals["wfh"] = r["weight"]
            vals["bmi"] = round(r["weight"] / (r["height"] / 100) ** 2, 1)
        for key, v in vals.items():
            if not v:
                continue
            p = Point(d, key, float(v), m, corr)
            if m is None:
                p.note = "还没到预产期，标准表从足月出生算起，这次不比"
            elif key == "head" and m > 36:
                p.note = "头围的标准表只到 3 岁，这次不比"
            elif m > 81:
                p.note = "超出标准表的范围（6 岁 9 个月），这次不比"
            else:
                if key == "wfh":
                    kind, x = ("wfl" if m < 24 else "wfh"), float(r["height"])
                else:
                    kind, x = key, m
                lines = ref_at(kind, kid.sex, x, m)
                p.x = x
                if lines is None:
                    rng = "45～100 cm" if kind == "wfl" else "75～130 cm"
                    p.note = f"{height_name(m)}超出这张表的范围（{rng}），这次不比"
                else:
                    p.lines = [round(v_, 2) for v_ in lines]
                    p.band = band_of(p.value, lines)
                    if p.band == 0:
                        p.flags.append("在 P3 线以下")
                    elif p.band == 7:
                        p.flags.append("在 P97 线以上")
            out[key].append(p)
    for key, pts in out.items():
        last = None
        for p in pts:
            if p.band is None:
                continue
            if last is not None:
                same_kind = key != "wfh" or (last.months < 24) == (p.months < 24)
                c = crossed(last.band, p.band) if same_kind else []
                if len(c) >= 2:
                    p.cross, p.prev = c, last.date
                    p.flags.append(f"和上次（{last.date}）比跨过了 {'、'.join(c)} {len(c)} 条线")
            last = p
    return out

# ---------------------------------------------------------------- 接种和体检


@dataclass
class Item:
    kind: str       # 疫苗 / 体检
    code: str
    name: str
    date: _dt.date
    when: str
    detail: str     # 第几剂、预防什么；体检查什么
    option: str = ""  # 两种选一种时的说明
    status: str = ""


def _opt_note(code: str, opts: dict) -> tuple[bool, str]:
    """(要不要列, 说明)。乙脑、甲肝有减毒和灭活两种：选了就只列那种，没选两种都列。"""
    for key, label in (("je", "乙脑"), ("hepa", "甲肝")):
        groups = asset("vaccines.json")["options"][key]
        for kind, prefixes in groups.items():
            if any(code.startswith(p + "-") for p in prefixes):
                chosen = opts.get(key)
                if chosen:
                    return chosen == kind, ""
                return True, f"{label}疫苗有减毒和灭活两种，打其中一种就行，问接种门诊用哪种"
    return True, ""


def infer_opts(opts: dict, done) -> dict:
    """没选减毒还是灭活、但已经记了其中一种的，就按记的那种。"""
    out = dict(opts)
    for key, groups in asset("vaccines.json")["options"].items():
        if out.get(key):
            continue
        kinds = {kind for kind, prefixes in groups.items() for c in done if any(c.startswith(p_ + "-") for p_ in prefixes)}
        if len(kinds) == 1:
            out[key] = kinds.pop()
    return out


OPT_LABEL = {"je": "乙脑", "hepa": "甲肝"}


def opt_key(code: str) -> str | None:
    for key, groups in asset("vaccines.json")["options"].items():
        if any(code.startswith(p + "-") for prefixes in groups.values() for p in prefixes):
            return key
    return None


def schedule(kid: Kid, opts: dict, done: dict, today: _dt.date) -> list[Item]:
    v = asset("vaccines.json")
    items: list[Item] = []
    by_code: dict[str, _dt.date] = {}
    for d in v["doses"]:
        keep, note = _opt_note(d["code"], opts)
        if not keep:
            continue
        if d.get("days_after"):
            base = by_code.get(d["days_after"]) or add_months(kid.birth, d["months"])
            day = base + _dt.timedelta(d["gap_days"])
        else:
            day = add_months(kid.birth, d["months"])
        by_code[d["code"]] = day
        items.append(Item("疫苗", d["code"], d["name"], day, d["when"], f"第 {d['dose']} 剂，预防{d['disease']}", note))
    for c in asset("checkups.json")["visits"]:
        day = kid.birth + _dt.timedelta(c["days"]) if "days" in c else add_months(kid.birth, c["months"])
        items.append(Item("体检", c["code"], c["name"], day, c["when"], c["items"]))
    for it in items:
        if it.code in done:
            it.status = "已打" if it.kind == "疫苗" else "已查"
        elif it.date < today:
            it.status = "已过时间，还没记" + ("已打：请问接种门诊怎么补" if it.kind == "疫苗" else "已查：问社区卫生服务中心还能不能补查")
        elif it.date == today:
            it.status = "今天"
        else:
            it.status = "待打" if it.kind == "疫苗" else "待查"
    items.sort(key=lambda i: (i.date, i.kind != "疫苗"))
    return items


def all_codes() -> set[str]:
    return {d["code"] for d in asset("vaccines.json")["doses"]} | {c["code"] for c in asset("checkups.json")["visits"]}

# ---------------------------------------------------------------- 活动和绘本


def seed_of(*parts) -> int:
    return int(hashlib.md5("|".join(map(str, parts)).encode()).hexdigest()[:8], 16)


def match_like(likes: list[str], words: list[str], text: str = "") -> list[str]:
    return [lk for lk in likes if any(lk in w or w in lk for w in words) or (len(lk) >= 2 and lk in text)]


def activity_pool(months: int, real_months: int) -> list[dict]:
    acts = asset("activities.json")["activities"]
    pool = [a for a in acts if a["min_m"] <= months < a["max_m"]]
    if real_months < 36 or months < 36:
        pool = [a for a in pool if not a["small_parts"]]  # 3 岁以下一律不排小零件
    return pool


@dataclass
class Day:
    date: _dt.date
    acts: list[dict]
    book: dict | None = None

    @property
    def minutes(self) -> int:
        return sum(a["minutes"] for a in self.acts)


def plan_days(months: int, real_months: int, start: _dt.date, days: int, minutes: int, likes: list[str], seed: int) -> list[Day]:
    pool = activity_pool(months, real_months)
    if not pool:
        raise UserError("这个月龄的活动库是空的")
    rng = random.Random(seed)
    skills = sorted({a["skill"] for a in pool})
    rng.shuffle(skills)
    used: set[str] = set()
    si = 0
    out = []
    for i in range(days):
        left, today_acts = minutes, []
        tried = 0
        while left > 0 and len(today_acts) < 4 and tried < len(skills):
            sk = skills[si % len(skills)]
            cand = [a for a in pool if a["skill"] == sk and a["id"] not in used and a["minutes"] <= left
                    and all(a["id"] != b["id"] for b in today_acts)]
            if not cand and all(a["id"] in used for a in pool if a["skill"] == sk):
                used -= {a["id"] for a in pool if a["skill"] == sk}  # 这一类都用过了，从头再来
                cand = [a for a in pool if a["skill"] == sk and a["minutes"] <= left and all(a["id"] != b["id"] for b in today_acts)]
            si += 1
            if not cand:
                tried += 1
                continue
            tried = 0
            liked = [a for a in cand if match_like(likes, a["tags"], a["name"] + a["materials"])]
            pick = rng.choice(liked or cand)  # 喜欢的先排，用过的这一轮不再排
            today_acts.append(pick)
            used.add(pick["id"])
            left -= pick["minutes"]
        if not today_acts:  # 时间比最短的活动还短：排一个最短的
            today_acts.append(min(pool, key=lambda a: (a["minutes"], a["id"])))
        out.append(Day(start + _dt.timedelta(i), today_acts))
    return out


def pick_books(months: int, likes: list[str], n: int, seed: int) -> list[dict]:
    y = months // 12
    books = [b for b in asset("books.json")["books"] if b["min_y"] <= y <= b["max_y"]]
    rng = random.Random(seed + 1)
    rng.shuffle(books)
    books.sort(key=lambda b: -len(match_like(likes, b["themes"], b["title"])))
    return books[:n]


def unknown_likes(likes: list[str], months: int, real_months: int) -> list[str]:
    pool = activity_pool(months, real_months)
    y = months // 12
    books = [b for b in asset("books.json")["books"] if b["min_y"] <= y <= b["max_y"]]
    return [lk for lk in likes
            if not any(match_like([lk], a["tags"], a["name"] + a["materials"]) for a in pool)
            and not any(match_like([lk], b["themes"], b["title"]) for b in books)]

# ---------------------------------------------------------------- 入园和上小学


def parse_cutoff(s: str) -> tuple[int, int]:
    m = re.fullmatch(r"\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})\s*日?\s*", s or "")
    if not m:
        raise UserError(f"--cutoff「{s}」看不懂，写成 08-31")
    mo, d = int(m[1]), int(m[2])
    try:
        _dt.date(2024, mo, d)
    except ValueError:
        raise UserError(f"--cutoff「{s}」不是有效日期") from None
    return mo, d


def enter_year(birth: _dt.date, years: int, cutoff: tuple[int, int]) -> int:
    """满 years 周岁的那天不晚于当年的截止日，就是这一年入学。"""
    full = add_months(birth, 12 * years)
    mo, d = cutoff
    if mo == 2 and d == 29:
        d = 28
    return full.year if full <= _dt.date(full.year, mo, d) else full.year + 1
