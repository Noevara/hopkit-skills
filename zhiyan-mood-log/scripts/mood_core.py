"""情绪记录与自助练习：数据、量表计分、睡眠计算、小结。只用标准库，全部在本机算。"""
from __future__ import annotations

import datetime as _dt
import json
import os
import re
import statistics as st
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import zy_life  # noqa: E402

DATA = "记录.json"
VERSION = 1

CRISIS = "你现在的感受很重要。请马上联系身边信任的人，或拨打心理援助热线 12356；有危险时拨打 110 或 120。"
EMERGENCY = "这可能很紧急：请立即拨打 120，或者马上去最近的急诊，不要等 AI 的回复。"
SAFETY = "先确保自己安全：有危险请立即拨打 110；遇到家暴可以报警，保存好伤情照片和就医记录。"
MSG = {"轻生": CRISIS, "急症": EMERGENCY, "人身安全": SAFETY}
NOT_DIAGNOSIS = "这是自评筛查的得分，不是诊断；是不是抑郁症、焦虑症，要由精神心理科医生当面评估。"
SEE_DOCTOR = "请找精神专科医院（精神卫生中心）、综合医院的精神心理科或心理门诊当面评估，可以把「情绪记录摘要.docx」带去。"
SLEEP_DOCTOR = ("如果入睡难、半夜醒了睡不着或者醒得太早，每周有三晚以上、持续三个月，或者白天已经很受影响，"
                "建议去医院的睡眠门诊或精神心理科看看。安眠药请按医生的处方吃，不要自己加量、减量或停药。")
LOW_MOOD_DOCTOR = "如果低落持续两周以上，或者已经影响到吃饭、睡觉、上班上学，建议去精神心理科或心理门诊看看；想先找人说说，可以拨打心理援助热线 12356。"
DISCLAIMER = ("这些记录和练习帮你看清自己的情绪、学几种放松方法，不是心理咨询，也不是诊断和治疗；"
              "情绪困扰持续两周以上或者影响到生活，请找精神心理科或心理门诊。有轻生的念头请马上拨打 12356，有危险时拨打 110 或 120。")


class UserError(Exception):
    pass


class Crisis(Exception):
    """用户写的内容里有危险信号：不保存，只给求助渠道。"""

    def __init__(self, hits):
        super().__init__("；".join(m for _, _, m in hits))
        self.hits = hits


def today() -> _dt.date:
    t = os.environ.get("ZY_MOOD_TODAY") if os.environ.get("ZY_MOOD_TEST") else None
    return _dt.date.fromisoformat(t) if t else _dt.date.today()


# ---------------------------------------------------------------- 危险信号

def check_flags(*texts: str) -> None:
    text = "\n".join(t for t in texts if t)
    hits = zy_life.red_flags(text)
    if hits:
        # 轻生排第一：12356 先给
        order = {"轻生": 0, "急症": 1, "人身安全": 2}
        raise Crisis(sorted(((k, w, MSG.get(k, m)) for k, w, m in hits), key=lambda h: order.get(h[0], 9)))


# ---------------------------------------------------------------- 存取

def load(folder: Path) -> dict:
    p = folder / DATA
    if not p.exists():
        return {"version": VERSION, "diary": [], "thoughts": [], "sleep": [], "scales": []}
    try:
        d = json.loads(p.read_text(encoding="utf-8-sig"))
    except (OSError, json.JSONDecodeError) as e:
        raise UserError(f"「{p.name}」读不出来（{e.__class__.__name__}），可能被改坏了；请从备份恢复，或换一个文件夹重新开始") from e
    for k in ("diary", "thoughts", "sleep", "scales"):
        d.setdefault(k, [])
    return d


def save(folder: Path, d: dict) -> bool:
    folder.mkdir(parents=True, exist_ok=True)
    p = folder / DATA
    first = not p.exists()
    tmp = p.with_name(p.name + ".tmp")
    tmp.write_text(json.dumps(d, ensure_ascii=False, indent=1), encoding="utf-8")
    os.replace(tmp, p)
    return first


# ---------------------------------------------------------------- 解析

def parse_date(s: str | None) -> _dt.date:
    if not s or s in ("今天", "today"):
        return today()
    if s in ("昨天", "yesterday"):
        return today() - _dt.timedelta(days=1)
    if s == "前天":
        return today() - _dt.timedelta(days=2)
    m = re.fullmatch(r"\s*(?:(\d{4})\s*[-/.年])?\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})\s*日?\s*", s)
    if not m:
        raise UserError(f"日期「{s}」看不懂，请写成 2026-11-08 或 11-08")
    y = int(m.group(1)) if m.group(1) else today().year
    try:
        d = _dt.date(y, int(m.group(2)), int(m.group(3)))
    except ValueError as e:
        raise UserError(f"日期「{s}」不存在") from e
    if not m.group(1) and d > today():
        d = d.replace(year=y - 1)
    if d > today():
        raise UserError(f"日期 {d} 在今天以后，请核对")
    return d


def parse_time(s: str | None, what: str = "时间") -> str | None:
    if s is None or s == "":
        return None
    m = re.fullmatch(r"\s*(\d{1,2})\s*[:：点]\s*(\d{1,2})?\s*分?\s*", s)
    if not m:
        raise UserError(f"{what}「{s}」看不懂，请写成 23:30 这样的 24 小时制")
    h, mi = int(m.group(1)), int(m.group(2) or 0)
    if h > 24 or mi > 59 or (h == 24 and mi):
        raise UserError(f"{what}「{s}」不存在")
    return f"{h % 24:02d}:{mi:02d}"


def parse_mood(v) -> int:
    try:
        f = float(str(v).replace("分", "").strip())
    except ValueError as e:
        raise UserError(f"情绪分「{v}」要写 0～10 的整数（0 最糟，5 一般，10 最好）") from e
    if f != int(f) or not 0 <= f <= 10:
        raise UserError(f"情绪分「{v}」要写 0～10 的整数（0 最糟，5 一般，10 最好）")
    return int(f)


_FEEL = re.compile(r"^\s*([^\d\s:：,，、%]{1,8})\s*[:：]?\s*(\d{1,3})?\s*%?\s*$")


def parse_feels(s) -> list[dict]:
    """「焦虑60,疲惫」→ [{"name":"焦虑","level":60},{"name":"疲惫"}]"""
    if not s:
        return []
    items = s if isinstance(s, list) else re.split(r"[,，、;；/]+", str(s))
    out, seen = [], set()
    for it in items:
        if isinstance(it, dict):
            name, lv = str(it.get("name", "")).strip(), it.get("level")
        else:
            if not str(it).strip():
                continue
            m = _FEEL.match(str(it))
            if not m:
                raise UserError(f"情绪「{it}」看不懂：写情绪名，后面可以跟 0～100 的强度，如「焦虑60」")
            name, lv = m.group(1), m.group(2)
        if not name:
            continue
        if lv is not None and lv != "":
            lv = int(lv)
            if not 0 <= lv <= 100:
                raise UserError(f"「{name}」的强度要在 0～100 之间")
        else:
            lv = None
        if name in seen:
            continue
        seen.add(name)
        out.append({"name": name, "level": lv})
    return out


def feels_text(fs: list[dict]) -> str:
    return "、".join(f["name"] + (f" {f['level']}" if f.get("level") is not None else "") for f in fs)


def parse_hours(v) -> float | None:
    if v is None or v == "":
        return None
    s = str(v).strip().replace("小时", "h").replace("个半", ".5").replace("半", ".5")
    m = re.fullmatch(r"(\d+(?:\.\d+)?)\s*h?\s*(?:(\d{1,2})\s*(?:分|min|m))?", s)
    if not m:
        raise UserError(f"睡眠时长「{v}」看不懂，请写小时数，如 6.5")
    h = float(m.group(1)) + (int(m.group(2)) / 60 if m.group(2) else 0)
    if not 0 <= h <= 20:
        raise UserError(f"睡眠时长「{v}」不太对，请核对")
    return round(h, 2)


def parse_tags(s) -> list[str]:
    if not s:
        return []
    items = s if isinstance(s, list) else re.split(r"[,，、;；/#\s]+", str(s))
    out = []
    for t in items:
        t = str(t).strip().lstrip("#")
        if t and t not in out:
            if len(t) > 12:
                raise UserError(f"标签「{t}」太长了，标签用几个字概括（如 加班、运动、和家人吵架）")
            out.append(t)
    return out


# ---------------------------------------------------------------- 日记

def diary_entry(date, time, mood, feels, event, sleep_h, tags, note) -> dict:
    e = {"date": parse_date(date).isoformat()}
    t = parse_time(time)
    if t:
        e["time"] = t
    if mood is None or mood == "":
        raise UserError("要写今天的情绪分（0～10）：0 最糟，5 一般，10 最好")
    e["mood"] = parse_mood(mood)
    fs = parse_feels(feels)
    if fs:
        e["feels"] = fs
    for k, v in (("event", event), ("note", note)):
        if v and str(v).strip():
            if len(str(v)) > 2000:
                raise UserError("一条记录最多写 2000 字，长的请分几条记")
            e[k] = str(v).strip()
    h = parse_hours(sleep_h)
    if h is not None:
        e["sleep_h"] = h
    tg = parse_tags(tags)
    if tg:
        e["tags"] = tg
    return e


def entry_text(e: dict) -> str:
    return "\n".join([e.get("event", ""), e.get("note", ""), feels_text(e.get("feels", [])), " ".join(e.get("tags", []))])


# ---------------------------------------------------------------- 想法记录

TRAPS = {
    "非黑即白": "只有好和坏两头，没有中间（「不是满分就是失败」）",
    "以偏概全": "一件事就推到全部（「我总是搞砸」「从来没人在乎我」）",
    "只看坏的": "盯着一处不好，看不见其他（一百句表扬只记得一句批评）",
    "否定好的": "好的不算数（「那只是运气」「谁都做得到」）",
    "读心术": "没问就认定别人在想什么（「他肯定觉得我很蠢」）",
    "预言坏结果": "没发生就认定会很糟（「面试肯定过不了」）",
    "往最坏处想": "把事情放大成灾难（「这次错了我就完了」）",
    "感觉当事实": "我觉得是这样，所以就是这样（「我觉得没用，所以我就是没用」）",
    "应该句式": "用「应该、必须」要求自己或别人（「我应该做到完美」）",
    "贴标签": "用一个词给人下定论（「我是个废物」「他是个坏人」）",
    "都怪自己": "不是自己能决定的事也揽到自己身上（「孩子考不好全是我的错」）",
}

QUESTIONS = [
    ("situation", "当时发生了什么？（什么时候、在哪里、和谁、在做什么，只写事实）"),
    ("feels", "当时有什么情绪？每种有多强（0～100）？"),
    ("thought", "那一刻脑子里闪过的想法是什么？最让你难受的是哪一句？"),
    ("evidence_for", "有哪些事实支持这个想法？"),
    ("evidence_against", "有哪些事实不支持这个想法？"),
    ("friend", "如果是好朋友遇到同样的事、这样想，你会对他说什么？"),
    ("balanced", "换一个更全面的说法，会是什么？（用你自己的话写）"),
    ("feels_after", "现在再看，刚才那些情绪各有多强（0～100）？"),
]


def thought_entry(raw: dict) -> dict:
    e = {"date": parse_date(raw.get("date")).isoformat()}
    t = parse_time(raw.get("time"))
    if t:
        e["time"] = t
    for k in ("situation", "thought", "evidence_for", "evidence_against", "friend", "balanced", "action"):
        v = raw.get(k)
        if v and str(v).strip():
            if len(str(v)) > 2000:
                raise UserError("每一栏最多写 2000 字")
            e[k] = str(v).strip()
    if "situation" not in e:
        raise UserError("要写「当时发生了什么」（--situation）")
    if "thought" not in e:
        raise UserError("要写「当时脑子里的想法」（--thought），这是想法记录的核心")
    fs = parse_feels(raw.get("feels"))
    if not fs:
        raise UserError("要写当时的情绪（--feels，如「焦虑80,难过60」）")
    e["feels"] = fs
    fa = parse_feels(raw.get("feels_after"))
    if fa:
        e["feels_after"] = fa
    traps = parse_tags(raw.get("traps"))
    bad = [x for x in traps if x not in TRAPS]
    if bad:
        raise UserError(f"「{'、'.join(bad)}」不在思维误区清单里，可选：{'、'.join(TRAPS)}")
    if traps:
        e["traps"] = traps
    return e


def thought_text(e: dict) -> str:
    return "\n".join(str(e.get(k, "")) for k in ("situation", "thought", "evidence_for", "evidence_against", "friend",
                                                  "balanced", "action")) + "\n" + feels_text(e.get("feels", []))


def feel_change(e: dict) -> list[str]:
    after = {f["name"]: f.get("level") for f in e.get("feels_after", [])}
    out = []
    for f in e.get("feels", []):
        a = after.get(f["name"])
        if f.get("level") is not None and a is not None:
            out.append(f"{f['name']} {f['level']}→{a}")
    return out


# ---------------------------------------------------------------- 睡眠

def _mins(t: str) -> int:
    h, m = t.split(":")
    return int(h) * 60 + int(m)


def _span(a: str, b: str) -> int:
    """a 到 b 的分钟数（跨过午夜也算）"""
    d = _mins(b) - _mins(a)
    return d if d >= 0 else d + 1440


def sleep_entry(date, bed, latency, wake, up, awake, nap, quality, asleep=None) -> dict:
    e = {"date": parse_date(date).isoformat()}
    bed_t, wake_t = parse_time(bed, "上床时间"), parse_time(wake, "醒来时间")
    if not bed_t or not wake_t:
        raise UserError("至少要写上床时间（--bed）和早上醒来的时间（--wake）")
    up_t = parse_time(up, "起床时间") or wake_t
    asleep_t = parse_time(asleep, "睡着的时间")
    if asleep_t is not None:
        lat = _span(bed_t, asleep_t)
        if lat > 12 * 60:
            raise UserError("睡着的时间比上床时间还早，请核对")
    else:
        lat = int(_num(latency, "入睡用了多久", 0))
    awk = int(_num(awake, "半夜醒着的时间", 0))
    tib = _span(bed_t, up_t)
    if tib == 0 or tib > 16 * 60:
        raise UserError(f"上床 {bed_t} 到起床 {up_t} 算出来是 {tib // 60} 小时，不太对，请核对")
    wake_from_bed = _span(bed_t, wake_t)
    if wake_from_bed > tib:
        raise UserError("醒来时间比起床时间晚，请核对（醒来写睁眼的时间，起床写离开床的时间）")
    tst = wake_from_bed - lat - awk
    if tst < 0:
        raise UserError("入睡用的时间加上半夜醒着的时间，比在床上的时间还长，请核对")
    e.update({"bed": bed_t, "latency_min": lat, "wake": wake_t, "up": up_t, "awake_min": awk,
              "in_bed_min": tib, "sleep_min": tst, "efficiency": round(tst / tib * 100)})
    n = _num(nap, "白天小睡", None)
    if n is not None:
        e["nap_min"] = int(n)
    if quality not in (None, ""):
        q = int(_num(quality, "睡得怎么样", None))
        if not 1 <= q <= 5:
            raise UserError("睡得怎么样（--quality）写 1～5：1 很差，3 一般，5 很好")
        e["quality"] = q
    return e


def _num(v, what, default):
    if v is None or v == "":
        return default
    s = str(v).strip().replace("分钟", "").replace("分", "").replace("min", "")
    try:
        f = float(s)
    except ValueError as e:
        raise UserError(f"{what}「{v}」要写分钟数") from e
    if f < 0 or f > 24 * 60:
        raise UserError(f"{what}「{v}」不太对，请核对")
    return f


def hm(mins: float) -> str:
    mins = int(round(mins))
    if mins < 60:
        return f"{mins} 分钟"
    return f"{mins // 60} 小时" + (f" {mins % 60} 分" if mins % 60 else "")


def sleep_summary(rows: list[dict], days: int = 14) -> dict | None:
    end = today()
    rs = [r for r in rows if (end - _dt.date.fromisoformat(r["date"])).days < days]
    if not rs:
        return None
    hard = [r for r in rs if r["latency_min"] > 30 or r["awake_min"] > 30]
    return {"nights": len(rs), "days": days,
            "in_bed": st.mean(r["in_bed_min"] for r in rs), "sleep": st.mean(r["sleep_min"] for r in rs),
            "latency": st.mean(r["latency_min"] for r in rs), "awake": st.mean(r["awake_min"] for r in rs),
            "eff": round(sum(r["sleep_min"] for r in rs) / sum(r["in_bed_min"] for r in rs) * 100),
            "hard": len(hard), "short": sum(1 for r in rs if r["sleep_min"] < 6 * 60)}


SLEEP_TIPS = [
    "每天同一时间起床，周末也一样（比几点睡更要紧）。",
    "困了再上床；床只用来睡觉，不在床上刷手机、看剧、工作。",
    "躺下大约 20 分钟还睡不着，就起来到别的房间做点安静的事（光线调暗），困了再回床上。",
    "白天小睡不超过 30 分钟，下午三点以后不睡。",
    "下午起不喝咖啡、浓茶、功能饮料；睡前不喝酒、不抽烟。",
    "睡前一小时把手机、电脑放远一点，灯光调暗。",
    "晚饭不要太饱，睡前少喝水。",
    "白天多晒太阳、规律运动，但睡前两三个小时不做剧烈运动。",
    "卧室保持暗、安静、偏凉；看不到钟，半夜醒了不看时间。",
    "睡前有放不下的事，写在纸上留到明天处理。",
]


# ---------------------------------------------------------------- 量表

OPTS = ["从来没有", "有几天", "刚超过一半天数", "接近每天"]
DIFFICULTY = ["完全没有困难", "有一些困难", "非常困难", "极度困难"]
SCALES = {
    "phq9": {
        "name": "PHQ-9", "full": "病人健康状况问卷（PHQ-9）", "what": "抑郁症状",
        "stem": "在过去两周，您经常受到以下问题的困扰吗？",
        "items": ["做任何事都觉得沉闷或者根本不想做任何事", "情绪低落、抑郁或绝望", "难于入睡；半夜会醒，或相反，睡觉时间过多",
                  "觉得疲倦或没有活力", "胃口极差或饮食过量", "不喜欢自己──觉得自己做得不好、对自己失望或有负家人期望",
                  "难于集中精神做事，例如看报纸或看电视", "其它人反映你行动或说话迟缓；或者相反，你比平常活动更多──坐立不安、停不下来",
                  "想到自己最好去死或者自残"],
        "bands": [(0, 4, "没有或极轻微"), (5, 9, "轻度"), (10, 14, "中度"), (15, 19, "中重度"), (20, 27, "重度")],
        "difficulty": True,
    },
    "gad7": {
        "name": "GAD-7", "full": "广泛性焦虑量表（GAD-7）", "what": "焦虑症状",
        "stem": "在过去两周，您经常受到以下问题的困扰吗？",
        "items": ["感觉心神不安、焦虑或高度紧张", "不能停止或控制担心", "为各种各样的事情过度担心", "难以放松",
                  "非常不安静以至于难以坐定", "变得易恼火或易急躁", "害怕发生可怕的事情"],
        "bands": [(0, 4, "没有或极轻微"), (5, 9, "轻度"), (10, 14, "中度"), (15, 21, "重度")],
        "difficulty": False,
    },
}
COPYRIGHT = ("本问卷由 Robert L. Spitzer 博士、Janet B.W. Williams 博士、Kurt Kroenke 博士和同事用 Pfizer Inc. 提供的教育基金设计。"
             "无需准许即可复制、翻译、展示或分发。")


def scale_key(s: str) -> str:
    k = re.sub(r"[^a-z0-9]", "", (s or "").lower())
    if k in SCALES:
        return k
    raise UserError(f"量表「{s}」不认识，可选：phq9（抑郁症状）、gad7（焦虑症状）")


def parse_answers(key: str, s: str) -> list[int]:
    n = len(SCALES[key]["items"])
    raw = re.findall(r"\d", str(s or ""))
    if len(raw) != n or re.search(r"\d\d", str(s)):
        raise UserError(f"{SCALES[key]['name']} 有 {n} 题，请按题号顺序写 {n} 个 0～3 的数（如 {','.join(['1'] * n)}），现在是 {len(raw)} 个")
    a = [int(x) for x in raw]
    if any(x > 3 for x in a):
        raise UserError("每题只能选 0～3：0 从来没有，1 有几天，2 刚超过一半天数，3 接近每天")
    return a


def band(key: str, total: int) -> tuple[int, int, str]:
    for lo, hi, name in SCALES[key]["bands"]:
        if lo <= total <= hi:
            return lo, hi, name
    raise ValueError(total)


def score(key: str, answers: list[int], difficulty: int | None, date) -> dict:
    total = sum(answers)
    lo, hi, name = band(key, total)
    r = {"scale": key, "date": parse_date(date).isoformat(), "answers": answers, "total": total, "band": name,
         "range": f"{lo}～{hi}"}
    if difficulty is not None:
        r["difficulty"] = difficulty
    return r


def parse_difficulty(v) -> int | None:
    if v in (None, ""):
        return None
    s = str(v).strip()
    if s in DIFFICULTY:
        return DIFFICULTY.index(s)
    if s.isdigit() and int(s) <= 3:
        return int(s)
    raise UserError("对生活的影响（--difficulty）写 0～3：0 完全没有困难，1 有一些困难，2 非常困难，3 极度困难")


def score_lines(r: dict, prev: dict | None) -> list[str]:
    sc = SCALES[r["scale"]]
    out = [f"{sc['name']}（{r['date']}）：共 {r['total']} 分，落在 {r['range']} 分这一段（量表作者划分的「{r['band']}」{sc['what']}区间）。",
           NOT_DIAGNOSIS]
    if prev:
        diff = r["total"] - prev["total"]
        how = "一样" if diff == 0 else (f"高了 {diff} 分" if diff > 0 else f"低了 {-diff} 分")
        out.append(f"上一次是 {prev['date']}，{prev['total']} 分；这次比上次{how}。")
    if r["total"] >= 10:
        out.append(f"10 分及以上是量表作者建议做进一步评估的分界。{SEE_DOCTOR}")
    elif r.get("difficulty", 0) >= 2:
        out.append(f"你选了这些问题让生活「{DIFFICULTY[r['difficulty']]}」。{SEE_DOCTOR}")
    else:
        out.append("如果这些困扰持续两周以上，或者已经影响到工作、学习和生活，也可以去精神心理科或心理门诊看看。")
    return out


# ---------------------------------------------------------------- 日记小结

def by_day(diary: list[dict]) -> dict[_dt.date, float]:
    acc: dict[_dt.date, list[int]] = {}
    for e in diary:
        acc.setdefault(_dt.date.fromisoformat(e["date"]), []).append(e["mood"])
    return {d: st.mean(v) for d, v in sorted(acc.items())}


def window(diary: list[dict], days: int) -> list[dict]:
    end = today()
    return [e for e in diary if 0 <= (end - _dt.date.fromisoformat(e["date"])).days < days]


def f1(x: float) -> str:
    return f"{x:.1f}".rstrip("0").rstrip(".")


def diary_summary(d: dict, days: int) -> dict:
    es = window(d["diary"], days)
    daily = by_day(es)
    res: dict = {"days": days, "entries": len(es), "logged_days": len(daily)}
    if not es:
        return res
    vals = list(daily.values())
    res.update(mean=st.mean(vals), lo=min(vals), hi=max(vals), first=min(daily), last=max(daily))
    weeks: dict[_dt.date, list[float]] = {}
    for dd, v in daily.items():
        weeks.setdefault(dd - _dt.timedelta(days=dd.weekday()), []).append(v)
    res["weeks"] = [(w, len(v), st.mean(v), min(v), max(v)) for w, v in sorted(weeks.items())]
    feels: dict[str, list] = {}
    for e in es:
        for f in e.get("feels", []):
            feels.setdefault(f["name"], []).append(f.get("level"))
    res["feels"] = sorted(((k, len(v), st.mean([x for x in v if x is not None]) if any(x is not None for x in v) else None)
                           for k, v in feels.items()), key=lambda x: (-x[1], x[0]))
    # 记了睡眠的日子：睡不到 6 小时 vs 6 小时以上（只是对照，不说谁导致谁）
    sl: dict[_dt.date, float] = {}
    for e in es:
        if "sleep_h" in e:
            sl[_dt.date.fromisoformat(e["date"])] = e["sleep_h"]
    for r in d.get("sleep", []):
        dd = _dt.date.fromisoformat(r["date"])
        if dd in daily and dd not in sl:
            sl[dd] = r["sleep_min"] / 60
    short = [daily[k] for k, h in sl.items() if k in daily and h < 6]
    enough = [daily[k] for k, h in sl.items() if k in daily and h >= 6]
    if len(short) >= 3 and len(enough) >= 3:
        res["sleep_cmp"] = (len(short), st.mean(short), len(enough), st.mean(enough))
    tags: dict[str, set] = {}
    for e in es:
        for t in e.get("tags", []):
            tags.setdefault(t, set()).add(_dt.date.fromisoformat(e["date"]))
    tc = []
    for t, ds in tags.items():
        other = [v for k, v in daily.items() if k not in ds]
        if len(ds) >= 3 and len(other) >= 3:
            tc.append((t, len(ds), st.mean(daily[k] for k in ds), st.mean(other)))
    res["tags"] = sorted(tc, key=lambda x: x[2])
    # 最近 14 天里情绪分 ≤3 的天数
    recent = {k: v for k, v in by_day(window(d["diary"], 14)).items()}
    res["low14"] = sum(1 for v in recent.values() if v <= 3)
    res["logged14"] = len(recent)
    return res


def summary_md(d: dict, days: int) -> str:
    s = diary_summary(d, days)
    L = [f"# 情绪小结（最近 {days} 天，到 {today().isoformat()}）", ""]
    if not s["entries"]:
        L += ["这段时间还没有情绪记录。", ""]
    else:
        L += [f"- 记了 {s['logged_days']} 天、{s['entries']} 条（{s['first']} 到 {s['last']}）。",
              f"- 每天的情绪分（0 最糟，10 最好；一天记了几条取平均）：平均 {f1(s['mean'])}，最低 {f1(s['lo'])}，最高 {f1(s['hi'])}。", ""]
        L += ["## 每周", "", "| 周（从周一起） | 记了几天 | 平均 | 最低 | 最高 |", "|---|---|---|---|---|"]
        for w, n, m, lo, hi in s["weeks"]:
            L.append(f"| {w.isoformat()} | {n} | {f1(m)} | {f1(lo)} | {f1(hi)} |")
        L.append("")
        if s["feels"]:
            L += ["## 记得最多的情绪", "", "| 情绪 | 记了几次 | 平均强度（0～100） |", "|---|---|---|"]
            for k, n, m in s["feels"][:10]:
                L.append(f"| {k} | {n} | {f1(m) if m is not None else '—'} |")
            L.append("")
        if s.get("sleep_cmp") or s.get("tags"):
            L += ["## 记录里的对照", "", "下面只是把记录分开来比一比，不说明谁导致了谁；记的天数少的时候，差别可能只是碰巧。", ""]
            if s.get("sleep_cmp"):
                ns, ms, ne, me = s["sleep_cmp"]
                L.append(f"- 睡不到 6 小时的 {ns} 天，情绪分平均 {f1(ms)}；睡 6 小时以上的 {ne} 天，平均 {f1(me)}。")
            for t, n, m, mo in s.get("tags", []):
                L.append(f"- 标了「{t}」的 {n} 天，情绪分平均 {f1(m)}；其他日子平均 {f1(mo)}。")
            L.append("")
        if s["low14"] >= 7:
            L += ["## 提醒", "", f"最近 14 天记了 {s['logged14']} 天，其中 {s['low14']} 天情绪分在 3 分及以下。{LOW_MOOD_DOCTOR}", ""]
    ss = sleep_summary(d.get("sleep", []), 14)
    if ss:
        L += ["## 睡眠（最近 14 天）", "",
              f"- 记了 {ss['nights']} 晚：平均在床上 {hm(ss['in_bed'])}，睡着 {hm(ss['sleep'])}，入睡用 {hm(ss['latency'])}，"
              f"半夜醒着 {hm(ss['awake'])}；睡着的时间占在床上时间的 {ss['eff']}%。",
              f"- 入睡超过 30 分钟或半夜醒着超过 30 分钟的有 {ss['hard']} 晚；睡着不到 6 小时的有 {ss['short']} 晚。", ""]
    sc = [r for r in d.get("scales", []) if (today() - _dt.date.fromisoformat(r["date"])).days < max(days, 90)]
    if sc:
        L += ["## 自评量表", "", "| 日期 | 量表 | 得分 | 区间 |", "|---|---|---|---|"]
        for r in sorted(sc, key=lambda r: (r["date"], r["scale"])):
            L.append(f"| {r['date']} | {SCALES[r['scale']]['name']} | {r['total']} | {r['range']}（{r['band']}） |")
        L += ["", NOT_DIAGNOSIS, ""]
    th = [t for t in d.get("thoughts", []) if (today() - _dt.date.fromisoformat(t["date"])).days < days]
    if th:
        L += ["## 想法记录", "", f"这段时间填了 {len(th)} 张。"]
        traps: dict[str, int] = {}
        for t in th:
            for x in t.get("traps", []):
                traps[x] = traps.get(x, 0) + 1
        if traps:
            L.append("自己勾的思维误区：" + "、".join(f"{k} {v} 次" for k, v in sorted(traps.items(), key=lambda x: -x[1])) + "。")
        ch = [c for t in th for c in feel_change(t)]
        if ch:
            L.append("填完前后的情绪强度：" + "；".join(ch[:12]) + "。")
        L.append("")
    L += ["---", "", DISCLAIMER, ""]
    return "\n".join(L)
