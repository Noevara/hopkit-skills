"""毕业倒排与每周复盘的计算部分：只用标准库。技能 zhiyan-grad-plan 和工作台「毕业倒排与每周复盘」共用这一份
（工作台读 studio/skills 里的副本，见 studio/app/gradcore.py），改算法、改文字只改这里。

- 倒排：从答辩日期往回推送审、预答辩、学位论文初稿、开始写，再按每篇小论文的进度和审稿周期推出最晚投稿、最晚开写的日子；
  看今天离每个「最晚开始」还有多少天，给出「时间够 / 比较紧 / 已经晚了」。
- Plan B：按期的最低路径、推迟一学期后的新日子、最坏情况要问清的事。学校的规定一律写成「去问学院」，不编条款。
- 一周节奏表：固定的课和组会先占位，再把深度工作块放进精力最好的时段，留出休息。
- 每天三行打卡、每周复盘（打卡天数、深度工作时长、时间黑洞、卡住的事、到期的节点）和给导师的周报。
说话的口气：进度落后只说怎么调，不责备。
提到别的功能的地方写在 PLACES 里：默认是技能里的说法，工作台载入后换成工作台的入口。
"""
import datetime as _dt
import os
import re
from typing import Any, Optional


class UserError(ValueError):
    """填的内容不对，消息是给用户看的整句。"""


DEGREES = {"master": "硕士", "phd": "博士"}
# 默认的时间（都可以在表上改，以学院通知为准）
DEFAULTS = {
    "master": {"review_weeks": 6, "pre_weeks": 4, "draft_weeks": 4, "write_months": 3},
    "phd": {"review_weeks": 8, "pre_weeks": 4, "draft_weeks": 6, "write_months": 6},
}
PAPER_STATUS = {
    "idea": "还没开始（要做实验 / 收数据）",
    "data": "数据在收 / 实验在做",
    "writing": "在写",
    "submitted": "已投稿，等审稿",
    "revising": "返修中",
    "accepted": "已接收",
}
PAPER_WRITE_MONTHS = 2.0     # 写一篇小论文（到能交导师）
PAPER_ADVISOR_WEEKS = 2      # 导师改、定稿到投出
PAPER_REVISE_MONTHS = 2.0    # 返修中：改完再审到接收
ANCHORS = {"review": "送审前", "defense": "答辩前"}
THESIS = {"none": "还没开始写", "writing": "在写", "drafted": "初稿已经交导师"}
SLOTS = (("am", "上午"), ("pm", "下午"), ("eve", "晚上"))
DAYS = ("周一", "周二", "周三", "周四", "周五", "周六", "周日")
RESTS = {"sun": "周日休息", "weekend": "周六下午和周日休息", "none": "不固定休息"}
HOLES = ["刷手机", "无效看文献", "反复改方向", "假装在忙", "杂事和会", "拖着不想做", "身体不舒服"]
MAX_PAPERS = 6
MAX_EXTRA = 8
MAX_FIXED = 21

DISCLAIMER = ("时间都是按你填的要求和常见的周期倒推的「最晚」日子，学校、学院的具体要求（成果要求、送审和答辩时间、延期规定）"
              "以研究生院和学院的通知为准，拿不准的去问教务老师和导师。")
DEEP_TIPS = [
    "深度工作块：一次 90～120 分钟，只做一件事，手机放到够不着的地方。",
    "前一天晚上写好明天第一块要做的那一件事，第二天坐下就开始。",
    "邮件、报销、整理文件这些浅的活集中放到下午或精力差的时段。",
]
NOT_BLAME = "进度落后很常见，不说明你不行，只说明原计划要调：往后挪、砍掉一部分，或者找人帮一把。"
# 提到别的功能时的说法（技能里）；工作台在 studio/app/gradcore.py 里换成自己的入口
PLACES = {
    "journal": "可以用「选刊与投稿建议」技能看各刊的审稿周期",
    "talk_delay": "跟导师和家里谈推迟，可以先用「学术英文邮件」技能列好谈话要点、写好约谈的消息。",
    "mood": "可以用「情绪记录与自助练习」技能记下来",
    "say_no": "推不掉的额外的活，可以用「学术英文邮件」技能写一段温和拒绝的话。",
    "planb": "可以看「毕业倒排时间表.docx」里的 Plan B",
}
# 骚扰、霸凌、被要求造假、克扣劳务费：不只是时间管理的问题，照常保存，另外提醒正式渠道（和 studio/app/talk.py 的 _FORMAL 一致，测试会查）
FORMAL_RX = re.compile(
    r"性骚扰|骚扰我|动手动脚|摸我|霸凌|辱骂|人身攻击|当众羞辱|PUA|pua|精神控制|"
    r"(?:威胁|扬言|说)(?:要)?(?:我)?(?:不让|不给)(?:我)?(?:毕业|答辩|签字)|卡(?:我的)?毕业|"
    r"(?:让|逼|要求|叫)我(?:去)?(?:造|编|改|伪造|篡改|美化)(?:一下)?(?:实验)?数据|数据造假|伪造数据|篡改数据|学术不端|"
    r"(?:让|逼|要求)我(?:给[^，。]{1,6})?代写|署名(?:交易|买卖)|买(?:卖)?(?:论文)?署名|"
    r"克扣|扣(?:我的?)?(?:劳务费|补助|工资)|(?:劳务费|补助)(?:一直)?(?:不发|没发|被扣|被克扣)|"
    r"(?:让|逼)我(?:去)?(?:给他|帮他|替他)?(?:接送孩子|搬家|做家务|干私活|打扫他家)")
_NEG = re.compile(r"(?:没有|没|无|不(?![住了])|否认|未见|未出现|防止|避免|以免|谨防|预防|当心|小心)[^，。；\n]{0,3}$")
FORMAL_TIP = ("你写到的事（骚扰、霸凌、被要求改数据、克扣劳务费这类）不只是时间管理的问题：可以找学院（辅导员、分管研究生的老师）、"
              "研究生院，或学校的纪检监察、学术委员会这类正式渠道反映，先把聊天记录、邮件截图备份好。")


def formal(text: str) -> bool:
    for m in FORMAL_RX.finditer(text or ""):
        if not _NEG.search(text[max(0, m.start() - 6):m.start()]):
            return True
    return False


# ---------------------------------------------------------------- 小工具

def today() -> _dt.date:  # 工作台换成北京时间；测试时可以用 ZY_GRAD_TEST + ZY_GRAD_TODAY 定住
    t = os.environ.get("ZY_GRAD_TODAY") if os.environ.get("ZY_GRAD_TEST") else None
    return _dt.date.fromisoformat(t) if t else _dt.date.today()


def parse_date(v: Any, what: str, required: bool = False) -> Optional[_dt.date]:
    if v in (None, ""):
        if required:
            raise UserError(f"{what}要填")
        return None
    if isinstance(v, _dt.date):
        return v
    s = str(v).strip()
    m = re.fullmatch(r"(\d{4})[-/.年](\d{1,2})(?:[-/.月](\d{1,2})日?)?月?", s)
    if not m:
        raise UserError(f"{what}的日期看不懂，请写成 2027-05-20 这样")
    try:
        return _dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3) or 1))
    except ValueError:
        raise UserError(f"{what}的日期不对，请检查一下") from None


def add_months(d: _dt.date, months: float) -> _dt.date:
    """加减月数，可以是小数（半个月按 15 天）。月底对不上时取那个月的最后一天。"""
    whole = int(months)
    frac = months - whole
    y, m = divmod(d.month - 1 + whole, 12)
    y, m = d.year + y, m + 1
    last = (_dt.date(y + (m == 12), m % 12 + 1, 1) - _dt.timedelta(days=1)).day
    out = _dt.date(y, m, min(d.day, last))
    return out + _dt.timedelta(days=round(frac * 30))


def iso(d: Optional[_dt.date]) -> str:
    return d.isoformat() if d else ""


def cn_date(d: _dt.date) -> str:
    return f"{d.year} 年 {d.month} 月 {d.day} 日"


def _num(v: Any, what: str, lo: float, hi: float, default: float) -> float:
    if v in (None, ""):
        return default
    try:
        n = float(v)
    except (TypeError, ValueError):
        raise UserError(f"{what}要填数字") from None
    if not lo <= n <= hi:
        raise UserError(f"{what}要在 {lo:g}～{hi:g} 之间")
    return n


def _txt(v: Any, limit: int) -> str:
    if v is None:
        return ""
    s = re.sub(r"[ \t　]+", " ", str(v).replace("\r\n", "\n")).strip()
    s = re.sub(r"\n{3,}", "\n\n", s)
    return s[:limit]


def week_start(d: _dt.date) -> _dt.date:
    return d - _dt.timedelta(days=d.weekday())


def fmt_n(x: float) -> str:
    return f"{x:.1f}".rstrip("0").rstrip(".")


# ---------------------------------------------------------------- 计划（表单 → 存下来的设定）

ALIASES = {
    "phd": ("博士", "博", "doctor"), "master": ("硕士", "硕", "研究生"),
    "review": ("送审前", "送审"), "defense": ("答辩前", "答辩"),
    "none": ("还没开始写", "还没开始", "没开始", "未开始"), "drafted": ("初稿已经交导师", "初稿已交导师", "初稿已交", "初稿交了"),
    "idea": ("还没开始",), "data": ("实验在做", "数据在收", "在做实验", "收数据"), "writing": ("在写", "写作中"),
    "submitted": ("已投", "已投稿", "在审"), "revising": ("返修", "返修中", "修改中"), "accepted": ("已接收", "接收", "录用", "已录用"),
}


def _pick(v: Any, table: dict, what: str, default: str) -> str:
    """表里的键或中文说法都认；空着用默认值；认不出就报错（不悄悄换成默认值）。"""
    if v in (None, ""):
        return default
    s = str(v).strip()
    for k in table:
        if s.lower() == k or s in ALIASES.get(k, ()) or s == table[k]:
            return k
    raise UserError(f"{what}「{s}」认不出来，请写成：" + "、".join(f"{k}（{table[k]}）" for k in table))


def plan_entry(raw: Any, now: Optional[_dt.date] = None) -> dict:
    now = now or today()
    if not isinstance(raw, dict):
        raise UserError("计划的内容格式不对")
    degree = _pick(raw.get("degree"), DEGREES, "学位", "master")
    dfl = DEFAULTS[degree]
    defense = parse_date(raw.get("defense"), "计划答辩的时间", required=True)
    if defense <= now:
        raise UserError("计划答辩的时间要在今天以后")
    p: dict[str, Any] = {
        "degree": degree,
        "defense": iso(defense),
        "start": iso(parse_date(raw.get("start"), "入学时间")),
        "max_date": iso(parse_date(raw.get("max_date"), "最长学习年限到期")),
        "review_weeks": int(_num(raw.get("review_weeks"), "送审到答辩的周数", 1, 26, dfl["review_weeks"])),
        "pre_weeks": int(_num(raw.get("pre_weeks"), "预答辩到送审的周数", 0, 26, dfl["pre_weeks"])),
        "draft_weeks": int(_num(raw.get("draft_weeks"), "初稿交导师到预答辩的周数", 1, 26, dfl["draft_weeks"])),
        "write_months": _num(raw.get("write_months"), "写学位论文要几个月", 0.5, 24, dfl["write_months"]),
        "anchor": _pick(raw.get("anchor"), ANCHORS, "小论文要在什么时候拿到接收", "review"),
        "thesis": _pick(raw.get("thesis"), THESIS, "学位论文进度", "none"),
        "need": None,
        "papers": [],
        "nodes": [],
    }
    if p["start"] and p["start"] >= p["defense"]:
        raise UserError("入学时间要早于答辩时间")
    papers = raw.get("papers") or []
    if not isinstance(papers, list) or len(papers) > MAX_PAPERS:
        raise UserError(f"小论文最多填 {MAX_PAPERS} 篇")
    for i, x in enumerate(papers):
        if not isinstance(x, dict):
            raise UserError("小论文的内容格式不对")
        st = _pick(x.get("status"), PAPER_STATUS, f"第 {i + 1} 篇小论文的进度", "idea")
        p["papers"].append({
            "name": _txt(x.get("name"), 40) or f"小论文 {i + 1}",
            "status": st,
            "cycle": _num(x.get("cycle"), f"第 {i + 1} 篇的审稿周期（月）", 0.5, 24, 6),
            "data_months": _num(x.get("data_months"), f"第 {i + 1} 篇的实验还要几个月", 0, 36, 3 if st == "idea" else 1.5),
        })
    need = raw.get("need")
    p["need"] = len(p["papers"]) if need in (None, "") else int(_num(need, "要求接收的小论文篇数", 0, MAX_PAPERS, 0))
    if p["need"] > len(p["papers"]):
        raise UserError(f"要求接收 {p['need']} 篇，下面只填了 {len(p['papers'])} 篇，请把每一篇都列上（还没开始的也列）")
    nodes = raw.get("nodes") or []
    if not isinstance(nodes, list) or len(nodes) > MAX_EXTRA:
        raise UserError(f"其他节点最多填 {MAX_EXTRA} 个")
    for x in nodes:
        if not isinstance(x, dict):
            raise UserError("其他节点的内容格式不对")
        name = _txt(x.get("name"), 30)
        if not name and not x.get("date"):
            continue
        if not name:
            raise UserError("每个节点都要写名字，例如「开题」「中期考核」")
        p["nodes"].append({"name": name, "date": iso(parse_date(x.get("date"), f"「{name}」", required=not x.get("done"))),
                           "done": bool(x.get("done"))})
    return p


def plan_text(p: dict) -> str:
    """检查危险说法用：用户自己写的字。"""
    return "\n".join([x["name"] for x in p.get("papers", [])] + [x["name"] for x in p.get("nodes", [])])


# ---------------------------------------------------------------- 倒排

def _ms(key: str, name: str, d: _dt.date, kind: str, note: str = "", done: bool = False, start: bool = False) -> dict:
    return {"key": key, "name": name, "date": d, "kind": kind, "note": note, "done": done, "start": start}


def schedule(p: dict, shift_months: float = 0, now: Optional[_dt.date] = None) -> dict:
    """倒排出所有节点。shift_months：整体往后挪几个月（算推迟一学期用）。"""
    now = now or today()
    D = add_months(parse_date(p["defense"], "答辩"), shift_months)
    S = D - _dt.timedelta(weeks=p["review_weeks"])
    P = S - _dt.timedelta(weeks=p["pre_weeks"])
    R = P - _dt.timedelta(weeks=p["draft_weeks"])
    W = add_months(R, -p["write_months"])
    out = [
        _ms("defense", "答辩", D, "fixed", "按你填的计划答辩时间"),
        _ms("review", "学位论文送审（盲审）", S, "latest", f"答辩前 {p['review_weeks']} 周；查重、送审材料按学院通知准备"),
        _ms("pre", "预答辩", P, "latest", f"送审前 {p['pre_weeks']} 周，留时间按预答辩意见修改" if p["pre_weeks"] else "和送审同时"),
        _ms("draft", "学位论文初稿交导师", R, "latest", f"预答辩前 {p['draft_weeks']} 周，给导师留出看和改的时间",
            done=p.get("thesis") == "drafted"),
        _ms("write", "开始写学位论文", W, "latest", f"按写 {fmt_n(p['write_months'])} 个月算；小论文能改写成章节的先改",
            done=p.get("thesis") in ("writing", "drafted"), start=True),
    ]
    A = S if p["anchor"] == "review" else D
    anchor = ANCHORS[p["anchor"]]
    # 小论文：已投、返修中的只等结果；没投的按准备程度排，写作一篇接一篇（越没准备的越晚写，最晚的那篇贴着截止日）
    pending = [x for x in p["papers"] if x["status"] != "accepted"]
    accepted = len(p["papers"]) - len(pending)
    papers_out = []
    order = {"writing": 0, "data": 1, "idea": 2}
    unwritten = sorted([x for x in pending if x["status"] in order], key=lambda x: order[x["status"]])
    slot_end: Optional[_dt.date] = None
    slots: dict[int, dict] = {}
    for x in reversed(unwritten):
        submit = add_months(A, -x["cycle"])
        if slot_end is not None:
            submit = min(submit, slot_end)
        done_write = submit - _dt.timedelta(weeks=PAPER_ADVISOR_WEEKS)
        start_write = add_months(done_write, -PAPER_WRITE_MONTHS)
        start_data = add_months(start_write, -x["data_months"]) if x["status"] in ("idea", "data") and x["data_months"] else None
        slots[id(x)] = {"submit": submit, "done_write": done_write, "start_write": start_write, "start_data": start_data}
        slot_end = start_write  # 上一篇（更有准备的）要在这篇开写前投出去
    for x in p["papers"]:
        n = x["name"]
        if x["status"] == "accepted":
            papers_out.append({"name": n, "status": x["status"], "lines": ["已接收"]})
            continue
        if x["status"] in ("submitted", "revising"):
            wait = PAPER_REVISE_MONTHS if x["status"] == "revising" else x["cycle"]
            expect = add_months(now, wait)
            out.append(_ms("p-" + n, f"{n}：最晚接收", A, "latest", f"{anchor}要拿到接收；按{'返修' if x['status'] == 'revising' else '审稿'}"
                           f"还要约 {fmt_n(wait)} 个月，预计 {iso(expect)} 前后有结果"))
            papers_out.append({"name": n, "status": x["status"], "expect": expect, "lines": [f"预计 {iso(expect)} 前后有结果"]})
            if expect > A:
                out[-1]["risk"] = True
            continue
        t = slots[id(x)]
        if t["start_data"]:
            out.append(_ms("pd-" + n, f"{n}：实验 / 数据最晚开始", t["start_data"], "latest",
                           f"按实验还要 {fmt_n(x['data_months'])} 个月算", done=x["status"] == "data", start=True))
        out.append(_ms("pw-" + n, f"{n}：最晚开始写", t["start_write"], "latest", f"写一篇按 {fmt_n(PAPER_WRITE_MONTHS)} 个月算",
                       done=x["status"] == "writing", start=True))
        out.append(_ms("ps-" + n, f"{n}：最晚投出", t["submit"], "latest",
                       f"按审稿到接收 {fmt_n(x['cycle'])} 个月倒推，{anchor}（{iso(A)}）要拿到接收"))
        papers_out.append({"name": n, "status": x["status"], **t})
    for x in p.get("nodes", []):
        if x.get("date"):
            out.append(_ms("n-" + x["name"], x["name"], parse_date(x["date"], x["name"]), "fixed", "你填的节点", done=x.get("done")))
        elif x.get("done"):  # 已完成又没写日期的节点：只在列表里显示
            out.append({"key": "n-" + x["name"], "name": x["name"], "date": None, "kind": "fixed", "note": "已完成", "done": True,
                        "start": False})
    for m in out:
        d = m["date"]
        m["days"] = (d - now).days if d else None
        if m["done"]:
            m["status"] = "done"
        elif d is None:
            m["status"] = "done"
        elif d < now:
            m["status"] = "late"
        elif m.get("risk"):
            m["status"] = "risk"
        elif (d - now).days <= (14 if m["start"] else 30):
            m["status"] = "soon"
        else:
            m["status"] = "ok"
    out.sort(key=lambda m: (m["date"] or _dt.date.min, m["key"]))
    short = max(0, p["need"] - accepted - len(pending))
    late = [m for m in out if m["status"] == "late"]
    risk = [m for m in out if m["status"] == "risk"]
    soon = [m for m in out if m["status"] == "soon" and m["start"]]
    if late or short:
        verdict, level = "按现在的要求，时间不够", "behind"
    elif risk:
        verdict, level = "时间比较紧，有的结果可能赶不上", "tight"
    elif soon:
        verdict, level = "时间比较紧，这两周就要开始", "tight"
    else:
        verdict, level = "时间够，照着节奏走，每个节点留了余量", "ok"
    lines = []
    if late:
        lines.append(f"有 {len(late)} 个节点已经过了最晚时间：" + "、".join(m["name"] for m in late[:4]) + ("等" if len(late) > 4 else "") + "。"
                     + NOT_BLAME)
    if risk:
        lines.append("、".join(m["name"].split("：")[0] for m in risk) + f"：按常见的审稿速度，结果可能赶不上{anchor}，"
                     "先准备好被拒后马上改投的期刊。")
    if short:
        lines.append(f"学院要求 {p['need']} 篇，现在列上的还差 {short} 篇。")
    starts = [m for m in out if m["start"] and not m["done"] and m["date"] and m["date"] >= now]
    if starts:
        nxt = starts[0]
        lines.append(f"下一个要动手的：{nxt['name']}（最晚 {iso(nxt['date'])}，还有 {nxt['days']} 天）。")
    if p.get("max_date") and D > parse_date(p["max_date"], "最长学习年限"):
        lines.append(f"注意：答辩时间 {iso(D)} 已经超过你填的最长学习年限 {p['max_date']}，要先问学院怎么办。")
    return {"defense": D, "anchor_date": A, "milestones": out, "papers": papers_out, "verdict": verdict, "level": level,
            "lines": lines, "focus": focus(p, out, now)}


def focus(p: dict, ms: list[dict], now: _dt.date) -> list[str]:
    """现在这段时间该做的事：手上正在做的、已经过了或 30 天内到「最晚开始」的、45 天内到期的节点；都没有就写下一个要开始的。"""
    out: list[str] = []

    def add(x: str) -> None:
        if x not in out:
            out.append(x)
    for x in p.get("papers", []):
        if x["status"] == "data":
            add(f"{x['name']}：做实验 / 收数据")
        elif x["status"] == "writing":
            add(f"{x['name']}：写")
        elif x["status"] == "revising":
            add(f"{x['name']}：返修")
    if p.get("thesis") == "writing":
        add("写学位论文")
    for m in ms:
        if m["done"] or not m["date"]:
            continue
        if m["start"] and m["date"] <= now + _dt.timedelta(days=30):
            add(m["name"].replace("：最晚开始写", "：写").replace("：实验 / 数据最晚开始", "：做实验 / 收数据")
                .replace("开始写学位论文", "写学位论文"))
    for m in ms:
        if not m["done"] and m["date"] and not m["start"] and now <= m["date"] <= now + _dt.timedelta(days=45):
            add(f"{m['name']}（{iso(m['date'])}）")
    if not out:
        nxt = next((m for m in ms if m["start"] and not m["done"] and m["date"]), None)
        if nxt:
            add("提前准备：" + nxt["name"].replace("最晚开始写", "写").replace("实验 / 数据最晚开始", "实验 / 数据")
                .replace("开始写学位论文", "学位论文"))
    return out[:4]


def gantt(p: dict, sch: dict, now: Optional[_dt.date] = None) -> list[dict]:
    """甘特图的每一行：{"name", "start", "end", "kind"}，kind 是 thesis / paper / wait / node；节点 start == end。"""
    now = now or today()
    ms = {m["key"]: m["date"] for m in sch["milestones"]}
    rows: list[dict] = []

    def add(name: str, a: Optional[_dt.date], b: Optional[_dt.date], kind: str) -> None:
        if a and b and b >= a:
            rows.append({"name": name, "start": a, "end": b, "kind": kind})
    thesis = p.get("thesis")
    if thesis != "drafted":
        add("写学位论文", max(ms["write"], now) if thesis == "writing" else ms["write"], ms["draft"], "thesis")
    add("导师看初稿、修改", ms["draft"], ms["pre"], "thesis")
    if ms["pre"] < ms["review"]:
        add("按预答辩意见修改", ms["pre"], ms["review"], "thesis")
    add("送审到答辩", ms["review"], ms["defense"], "wait")
    for x in sch["papers"]:
        n = x["name"]
        if x.get("expect"):
            add(f"{n}：等结果", now, x["expect"], "wait")
        elif x.get("submit"):
            if x.get("start_data"):
                add(f"{n}：实验 / 数据", max(x["start_data"], now) if x["status"] == "data" else x["start_data"],
                    x["start_write"], "paper")
            add(f"{n}：写", max(x["start_write"], now) if x["status"] == "writing" else x["start_write"], x["done_write"], "paper")
            add(f"{n}：导师改、投出", x["done_write"], x["submit"], "paper")
            add(f"{n}：审稿到接收", x["submit"], sch["anchor_date"], "wait")
    for m in sch["milestones"]:
        if m["key"].startswith("n-") and m["date"]:
            add(m["name"], m["date"], m["date"], "node")
    add("答辩", ms["defense"], ms["defense"], "node")
    return rows


def plan_b(p: dict, sch: dict, now: Optional[_dt.date] = None) -> dict:
    now = now or today()
    behind = sch["level"] != "ok"
    a = []
    papers_late = any(m["status"] in ("late", "risk", "soon") and m["key"].split("-")[0] in ("p", "pd", "pw", "ps")
                      for m in sch["milestones"])
    thesis_late = any(m["status"] in ("late", "soon") and m["key"] in ("write", "draft") for m in sch["milestones"])
    if papers_late or not sch["milestones"]:
        a += ["投审稿周期短、和你的工作匹配的期刊（" + PLACES["journal"] + "），被拒了一周内改投下一家，不来回耽误。",
              "跟导师确认：已投稿 / 录用通知、会议论文、专利能不能算成果（以学院的规定为准）。"]
    if thesis_late or not a:
        a += ["学位论文先写方法和结果这几章（能从小论文改写的先改），绪论和综述放到最后。",
              "每周固定几个深度工作块只写学位论文，写不完就先交导师看已经写好的部分。"]
    a.append("把还没做的事列出来，跟导师一起砍掉「锦上添花」的那部分，先保住达到要求的最低版本。")
    shift = schedule(p, 6, now)
    keys = {"review", "pre", "draft", "write"}
    b_dates = [f"{m['name']}：{iso(m['date'])}" for m in shift["milestones"] if m["key"] in keys or m["key"].startswith("ps-")]
    b = {"title": f"推迟一学期（答辩改到 {iso(shift['defense'])} 前后）",
         "dates": b_dates,
         "verdict": shift["verdict"],
         "ask": ["延期（延毕）申请的截止时间和流程，要谁签字", "推迟后的学费、住宿，奖学金、助学金、医保还能不能继续",
                 "已经有工作 offer、博士录取或签证的：入职、入学时间能不能往后推", "导师对推迟的看法和对下一学期的安排"],
         "talk": PLACES["talk_delay"]}
    if p.get("max_date") and shift["defense"] > parse_date(p["max_date"], "最长学习年限"):
        b["warn"] = f"推迟一学期后超过你填的最长学习年限（{p['max_date']}），这条路走不通的话直接看最坏情况。"
    c = {"title": "最坏情况：到最长期限成果还达不到",
         "ask": ["学校的最长学习年限是多久，到期前最晚什么时候申请答辩",
                 "能不能先答辩毕业、成果达到后再申请学位（有的学校允许，各校规定不同）",
                 "结业、转为硕士（博士生）这类安排的条件和后果"],
         "mind": "延毕和晚拿学位都不是人生的污点。先问清楚规定，把最坏情况落到纸上，大多数人会发现它比想象中能接受；"
                 "心里一直很难受、睡不好，" + PLACES["mood"] + "，也可以找学校的心理老师聊聊。"}
    return {"show": behind, "a": a, "b": b, "c": c}


# ---------------------------------------------------------------- 一周节奏表

def rhythm_entry(raw: Any) -> dict:
    if not isinstance(raw, dict):
        raw = {}
    best = raw.get("best") if raw.get("best") in dict(SLOTS) else "am"
    rest = raw.get("rest") if raw.get("rest") in RESTS else "sun"
    fixed = []
    items = raw.get("fixed") or []
    if not isinstance(items, list) or len(items) > MAX_FIXED:
        raise UserError(f"固定安排最多填 {MAX_FIXED} 个")
    for x in items:
        if not isinstance(x, dict):
            raise UserError("固定安排的内容格式不对")
        label = _txt(x.get("label"), 12)
        if not label:
            continue
        try:
            day = int(x.get("day"))
        except (TypeError, ValueError):
            raise UserError(f"「{label}」要选周几") from None
        if not 0 <= day <= 6 or x.get("slot") not in dict(SLOTS):
            raise UserError(f"「{label}」要选周几和上午 / 下午 / 晚上")
        fixed.append({"day": day, "slot": x["slot"], "label": label})
    return {"best": best, "rest": rest, "fixed": fixed,
            "blocks": int(_num(raw.get("blocks"), "每周深度工作块", 0, 14, 6))}


def rhythm(r: dict, focus_items: Optional[list[str]] = None) -> dict:
    """7 天 × 上午 / 下午 / 晚上。每格 {"kind": fixed|deep|light|rest|free, "label": …}。"""
    grid = [[None, None, None] for _ in range(7)]
    idx = {k: i for i, (k, _) in enumerate(SLOTS)}
    for x in r["fixed"]:
        cur = grid[x["day"]][idx[x["slot"]]]
        grid[x["day"]][idx[x["slot"]]] = {"kind": "fixed", "label": (cur["label"] + "、" if cur else "") + x["label"]}
    rest_cells = {"sun": [(6, 0), (6, 1), (6, 2)], "weekend": [(5, 1), (5, 2), (6, 0), (6, 1), (6, 2)], "none": []}[r["rest"]]
    for d, s in rest_cells:
        if grid[d][s] is None:
            grid[d][s] = {"kind": "rest", "label": "休息"}
    order = {"am": ["am", "pm", "eve"], "pm": ["pm", "am", "eve"], "eve": ["eve", "am", "pm"]}[r["best"]]
    task = (focus_items or ["最重要的那件事"])
    want, n = r["blocks"], 0
    for slot in order[:2]:
        for d in range(7):
            if n >= want:
                break
            if grid[d][idx[slot]] is None:
                grid[d][idx[slot]] = {"kind": "deep", "label": "深度工作：" + task[n % len(task)].split("（")[0]}
                n += 1
    # 晚上至少留两晚自由（运动、休息）
    free = 0
    for d in range(7):
        if grid[d][2] is None and free < 2 and r["best"] != "eve":
            grid[d][2] = {"kind": "free", "label": "自由 / 运动"}
            free += 1
    for d in range(7):
        for s in range(3):
            if grid[d][s] is None:
                grid[d][s] = {"kind": "light", "label": "浅工作：文献、邮件、整理数据" if s < 2 else "浅工作或休息"}
    notes = list(DEEP_TIPS)
    if n < want:
        notes.insert(0, f"按固定安排，这周只排得下 {n} 个深度工作块（想要 {want} 个），可以把一部分浅工作挪到晚上。")
    return {"grid": grid, "deep": n, "notes": notes}


# ---------------------------------------------------------------- 每天三行打卡

def day_entry(raw: Any, now: Optional[_dt.date] = None) -> dict:
    now = now or today()
    if not isinstance(raw, dict):
        raise UserError("打卡的内容格式不对")
    d = parse_date(raw.get("date"), "日期") or now
    if d > now:
        raise UserError("不能给以后的日子打卡")
    e = {"date": iso(d), "done": _txt(raw.get("done"), 500), "stuck": _txt(raw.get("stuck"), 500), "next": _txt(raw.get("next"), 500)}
    if not (e["done"] or e["stuck"] or e["next"]):
        raise UserError("三行至少写一行")
    e["deep_h"] = _num(raw.get("deep_h"), "深度工作时长", 0, 16, 0)
    holes = raw.get("holes") or []
    if isinstance(holes, str):
        holes = [h for h in re.split(r"[,，、]", holes) if h.strip()]
    if not isinstance(holes, list):
        raise UserError("时间黑洞的格式不对")
    holes = [str(x).strip() for x in holes if str(x).strip()]
    bad = [h for h in holes if h not in HOLES]
    if bad:
        raise UserError(f"时间黑洞「{bad[0]}」不在选项里，只能选：" + "、".join(HOLES))
    e["holes"] = [h for h in HOLES if h in holes]
    return e


def day_text(e: dict) -> str:
    return "\n".join(e.get(k) or "" for k in ("done", "stuck", "next"))


# ---------------------------------------------------------------- 每周复盘

HOLE_TIPS = {
    "刷手机": "深度工作的时候手机放到另一个房间，或者打开专注模式；想查资料先记在纸上，块结束了再查。",
    "无效看文献": "看文献前先写下这次要回答的一个问题，读完用三行写下答案；回答不了问题的先不读。",
    "反复改方向": "方向上反复犹豫，自己想很难定下来：约导师 15 分钟，带上两个备选方案请导师拍板。",
    "假装在忙": "整理文件、换模板、调格式这些看着忙的事放到下午；每天第一块时间做最难的那件。",
    "杂事和会": "杂事集中到一个下午处理；{say_no}",
    "拖着不想做": "把任务拆到 25 分钟内能做完的一小步（例如「只画第一张图的草稿」），先做 25 分钟再说。",
    "身体不舒服": "先顾身体：睡够、吃好、动一动。身体扛不住时，计划往后挪是正常的。",
}


def hole_tip(h: str) -> str:
    return HOLE_TIPS[h].format(**PLACES)


def week_entry(raw: Any, now: Optional[_dt.date] = None) -> dict:
    now = now or today()
    if not isinstance(raw, dict):
        raise UserError("复盘的内容格式不对")
    d = parse_date(raw.get("week"), "这一周") or now
    top3 = raw.get("top3") or []
    if isinstance(top3, str):
        top3 = top3.split("\n")
    if not isinstance(top3, list):
        raise UserError("下周三件事的格式不对")
    e = {"week": iso(week_start(d)), "best": _txt(raw.get("best"), 500), "ask": _txt(raw.get("ask"), 500),
         "top3": [t for t in (_txt(x, 200) for x in top3) if t][:3], "note": _txt(raw.get("note"), 1000)}
    if not (e["best"] or e["ask"] or e["top3"] or e["note"]):
        raise UserError("至少写一项")
    return e


def week_text(e: dict) -> str:
    return "\n".join([e.get("best") or "", e.get("ask") or "", e.get("note") or ""] + list(e.get("top3") or []))


def review(days: list[dict], week_of: _dt.date, plan: Optional[dict], rhythm_set: Optional[dict],
           saved: Optional[dict] = None, now: Optional[_dt.date] = None) -> dict:
    """一周（周一到周日）的复盘：打卡、深度工作、时间黑洞、卡住的事、节点，加上怎么调的建议。"""
    now = now or today()
    ws = week_start(week_of)
    we = ws + _dt.timedelta(days=6)
    rows = sorted([e for e in days if iso(ws) <= e["date"] <= iso(we)], key=lambda e: e["date"])
    upto = min(we, now)
    span = max(1, (upto - ws).days + 1) if upto >= ws else 7
    deep = sum(e.get("deep_h") or 0 for e in rows)
    blocks = (rhythm_set or {}).get("blocks", 6)
    target = blocks * 1.5 * span / 7
    holes: dict[str, int] = {}
    for e in rows:
        for h in e.get("holes") or []:
            holes[h] = holes.get(h, 0) + 1
    top_holes = sorted(holes.items(), key=lambda kv: (-kv[1], HOLES.index(kv[0])))
    stuck = [(e["date"], e["stuck"]) for e in rows if e.get("stuck")]
    done = [(e["date"], e["done"]) for e in rows if e.get("done")]
    tips = []
    if not rows:
        tips.append("这周还没打卡。没关系，从今天写一行开始：做了什么、卡在哪、明天做什么。")
    else:
        if target >= 1 and deep < target * 0.5:
            tips.append(f"深度工作 {fmt_n(deep)} 小时，不到计划（约 {fmt_n(target)} 小时）的一半。下周先只保住 {max(2, blocks // 2)} 块："
                        "放在精力最好的时段，前一天写好要做的那一件事。")
        for h, n in top_holes[:2]:
            if n >= 2 or len(rows) <= 2:
                tips.append(f"「{h}」这周出现了 {n} 天。{hole_tip(h)}")
        if len(stuck) >= 3:
            tips.append(f"「卡在哪」这周写了 {len(stuck)} 天。卡了好几天的事，值得找人问一句：导师、师兄师姐、同门，或者换个问法去查。")
    ms = []
    if plan:
        sch = schedule(plan, 0, now)
        for m in sch["milestones"]:
            if m["done"] or not m["date"]:
                continue
            if m["status"] == "late":
                ms.append(f"{m['name']}：最晚 {iso(m['date'])}，已经过了 {-m['days']} 天")
            elif m["date"] <= we + _dt.timedelta(days=28):
                ms.append(f"{m['name']}：最晚 {iso(m['date'])}，还有 {m['days']} 天")
        if any(m["status"] == "late" for m in sch["milestones"]):
            tips.append(NOT_BLAME + "下周和导师对一下：哪些往后挪、哪些砍掉（" + PLACES["planb"] + "）。")
    nexts = [e["next"] for e in rows if e.get("next")]
    return {"week": iso(ws), "end": iso(we), "checked": len(rows), "span": span, "deep": round(deep, 1), "target": round(target, 1),
            "holes": top_holes, "stuck": stuck, "done": done, "milestones": ms[:6], "tips": tips,
            "next_hint": nexts[-1] if nexts else "", "saved": saved}


def review_md(rv: dict) -> str:
    """自己看的复盘（含时间黑洞）。"""
    L = [f"# 每周复盘（{rv['week']} ～ {rv['end']}）", ""]
    L.append(f"- 打卡：{rv['checked']} 天")
    L.append(f"- 深度工作：{fmt_n(rv['deep'])} 小时" + (f"（计划约 {fmt_n(rv['target'])} 小时）" if rv["target"] >= 1 else ""))
    if rv["holes"]:
        L.append("- 时间黑洞：" + "、".join(f"{h} {n} 天" for h, n in rv["holes"]))
    L.append("")
    if rv["done"]:
        L += ["## 做了什么", ""] + [f"- {d[5:]}：{t}" for d, t in rv["done"]] + [""]
    if rv["stuck"]:
        L += ["## 卡在哪", ""] + [f"- {d[5:]}：{t}" for d, t in rv["stuck"]] + [""]
    if rv["milestones"]:
        L += ["## 近期的节点", ""] + [f"- {x}" for x in rv["milestones"]] + [""]
    if rv["tips"]:
        L += ["## 下周可以怎么调", ""] + [f"- {x}" for x in rv["tips"]] + [""]
    s = rv.get("saved") or {}
    if s:
        if s.get("best"):
            L += ["## 这周最满意的一件事", "", s["best"], ""]
        if s.get("top3"):
            L += ["## 下周最重要的三件事", ""] + [f"{i + 1}. {x}" for i, x in enumerate(s["top3"])] + [""]
        if s.get("ask"):
            L += ["## 需要找人帮忙的", "", s["ask"], ""]
        if s.get("note"):
            L += ["## 其他", "", s["note"], ""]
    return "\n".join(L).rstrip() + "\n"


def report_md(rv: dict) -> str:
    """给导师的周报：只放做了什么、遇到的问题、需要的支持、下周计划和节点，不放时间黑洞和时长。原话照用。"""
    s = rv.get("saved") or {}
    L = [f"# 周报（{rv['week']} ～ {rv['end']}）", "", "老师好，这是我这周的进展：", "", "## 本周完成", ""]
    L += [f"- {t}" for _, t in rv["done"]] or ["- 【这里填本周完成的事】"]
    L += ["", "## 遇到的问题", ""]
    L += [f"- {t}" for _, t in rv["stuck"]] or ["- 暂无"]
    L += ["", "## 需要您支持的", "", s.get("ask") or "【需要老师拍板、给资源或指导的事；没有就删掉这一节】", "", "## 下周计划", ""]
    if s.get("top3"):
        L += [f"{i + 1}. {x}" for i, x in enumerate(s["top3"])]
    elif rv.get("next_hint"):
        L += [f"- {rv['next_hint']}"]
    else:
        L += ["1. 【下周最重要的事】"]
    if rv["milestones"]:
        L += ["", "## 毕业节点", ""] + [f"- {x}" for x in rv["milestones"][:3]]
    return "\n".join(L).rstrip() + "\n"


def plan_md(p: dict, sch: dict, pb: dict, rh: Optional[dict]) -> str:
    L = [f"# 毕业倒排时间表（{DEGREES[p['degree']]}）", "", f"计划答辩：{cn_date(sch['defense'])}", "",
         f"**{sch['verdict']}**", ""]
    L += [f"- {x}" for x in sch["lines"]]
    L += ["", "## 里程碑", "", "| 最晚日期 | 节点 | 状态 | 说明 |", "|---|---|---|---|"]
    names = {"done": "✓ 已完成", "late": "✗ 已过最晚时间", "risk": "⚠ 可能赶不上", "soon": "⚠ 快到了", "ok": "还有时间"}
    for m in sch["milestones"]:
        d = iso(m["date"]) if m["date"] else "—"
        st = names[m["status"]] + (f"（{m['days']} 天后）" if m["status"] in ("soon", "ok") and m["days"] is not None else "")
        L.append(f"| {d} | {m['name']} | {st} | {m['note']} |")
    L += ["", "## Plan B", "", "### A. 按期答辩的最低路径", ""] + [f"- {x}" for x in pb["a"]]
    b = pb["b"]
    L += ["", f"### B. {b['title']}", "", f"推迟后：{b['verdict']}。", ""] + [f"- {x}" for x in b["dates"]]
    if b.get("warn"):
        L += ["", b["warn"]]
    L += ["", "要先问清楚的：", ""] + [f"- {x}" for x in b["ask"]] + ["", b["talk"]]
    c = pb["c"]
    L += ["", f"### C. {c['title']}", "", "要问清楚的：", ""] + [f"- {x}" for x in c["ask"]] + ["", c["mind"]]
    if rh:
        L += ["", "## 一周科研节奏", "", "| | " + " | ".join(DAYS) + " |", "|---" * 8 + "|"]
        for s, (_, sname) in enumerate(SLOTS):
            L.append(f"| {sname} | " + " | ".join(rh["grid"][d][s]["label"] for d in range(7)) + " |")
        L += [""] + [f"- {x}" for x in rh["notes"]]
    L += ["", DISCLAIMER]
    return "\n".join(L).rstrip() + "\n"
