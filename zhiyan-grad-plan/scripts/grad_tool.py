"""毕业倒排与每周复盘：全部在本机算，不联网、不扣费。

  plan     --template                          打印计划的填写模板（JSON），照着问用户、填好存成文件
           --from 计划.json | --json '{…}'      倒排、Plan B，写「毕业倒排时间表.docx」和「毕业倒排与打卡.xlsx」（含甘特图）
           --show                              只看现在存的计划倒排出来的结果（终端里看）
  rhythm   --best am|pm|eve --rest sun|weekend|none --blocks 6 --fixed "周一上午:组会,周三下午:上课"
                                               一周节奏表：固定安排先占位，深度工作块放进精力最好的时段
  day      --done … --stuck … --next … [--deep 3 --holes 刷手机,拖着不想做 --date 11-20] | --remove 2026-11-20
                                               每天三行打卡（同一天再打一次会换成新的）
  week     --best … --ask … --top3 "改第三章|跑对照组|约导师" [--note … --week 11-18]
                                               这一周的复盘（最满意的事、要找人帮的、下周三件事）
  review   [--week 11-18]                      一周复盘和给导师的周报：每周复盘_日期.md/.docx、周报_日期.md/.docx
  list     [--days 14]                         最近的打卡和复盘（终端里看）
  export                                       重新写倒排表 Word 和 Excel
  holes                                        时间黑洞的选项和对应的建议
  doctor                                       检查运行环境

退出码：0 完成；2 输入有问题（照提示改）；3 有危险信号（只给求助渠道，内容没保存）。
"""
from __future__ import annotations

import argparse
import datetime as _dt
import json
import os
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import grad_core as gc  # noqa: E402
import zy_life  # noqa: E402

DATA = "记录.json"
VERSION = 1
MAX_ROWS = 3000
PRIVACY = ("记录只存在这台电脑的「{dir}」文件夹里，不上传、不联网。别人也能用这台电脑的话，注意文件夹放在哪；"
           "不想要了，直接删掉整个文件夹就行。")
SELF = "你现在的感受很重要。请马上联系身边信任的人，或拨打心理援助热线 12356；有危险时拨打 110 或 120。"
OTHER = ("请不要让对方一个人待着，陪着对方，或者请别人陪着；把药、刀这类危险的东西拿开。"
         "请马上拨打心理援助热线 12356 问怎么做；有危险时拨打 110 或 120。")
EMERGENCY = "这可能很紧急：请立即拨打 120，或者马上去最近的急诊，不要等 AI 的回复。"
SAFETY = "先确保自己安全：有危险请立即拨打 110；遇到家暴可以报警，保存好伤情照片和就医记录。"
_OTHER = re.compile(r"(?:朋友|室友|舍友|同学|同门|同事|师兄|师姐|师弟|师妹|学长|学姐|学弟|学妹|家人|孩子|儿子|女儿|妈妈|爸爸|我妈|我爸|"
                    r"男朋友|女朋友|对象|老公|老婆|他|她)[^，。；\n]{0,8}$")
STATUS = {"done": "✓ 已完成", "late": "✗ 已过最晚时间", "risk": "⚠ 可能赶不上", "soon": "⚠ 快到了", "ok": "还有时间"}
DAY_CN = {"一": 0, "二": 1, "三": 2, "四": 3, "五": 4, "六": 5, "日": 6, "天": 6}
SLOT_CN = {"上午": "am", "早上": "am", "下午": "pm", "晚上": "eve"}
TEMPLATE = {
    "degree": "phd（博士）或 master（硕士）",
    "defense": "计划答辩的时间，如 2028-05-20（必填）",
    "start": "入学时间，如 2024-09（可不填）",
    "max_date": "最长学习年限到期，如 2030-06（可不填）",
    "need": "学院要求接收几篇小论文（数字；不填就按下面列的篇数）",
    "anchor": "review（送审前要拿到接收，默认）或 defense（答辩前拿到就行）",
    "thesis": "学位论文进度：none 还没开始写 / writing 在写 / drafted 初稿已经交导师",
    "papers": [{"name": "小论文一", "status": "idea 还没开始 / data 实验在做 / writing 在写 / submitted 已投 / revising 返修中 / accepted 已接收",
                "cycle": "目标期刊从投稿到接收大概几个月（默认 6）", "data_months": "实验 / 数据还要几个月（status 是 idea、data 时填）"}],
    "nodes": [{"name": "中期考核", "date": "2027-03-01"}, {"name": "开题", "done": True}],
    "review_weeks": "送审到答辩几周（默认硕士 6、博士 8，按学院通知改）",
    "pre_weeks": "预答辩到送审几周（默认 4）",
    "draft_weeks": "初稿交导师到预答辩几周（默认硕士 4、博士 6）",
    "write_months": "写学位论文要几个月（默认硕士 3、博士 6）",
}


class Crisis(Exception):
    def __init__(self, lines: list[str]):
        super().__init__("；".join(lines))
        self.lines = lines


# ---------------------------------------------------------------- 存取、检查

def _dir(a) -> Path:
    return Path(a.dir).expanduser()


def load(folder: Path) -> dict:
    p = folder / DATA
    if not p.exists():
        return {"version": VERSION, "plan": None, "rhythm": None, "day": [], "week": []}
    try:
        d = json.loads(p.read_text(encoding="utf-8-sig"))
    except (OSError, json.JSONDecodeError) as e:
        raise gc.UserError(f"「{p.name}」读不出来（{e.__class__.__name__}），可能被改坏了；请从备份恢复，或换一个文件夹重新开始") from e
    for k in ("plan", "rhythm"):
        d.setdefault(k, None)
    for k in ("day", "week"):
        d.setdefault(k, [])
    return d


def save(folder: Path, d: dict) -> None:
    if len(d["day"]) + len(d["week"]) > MAX_ROWS:
        raise gc.UserError(f"记录已经有 {MAX_ROWS} 条了，先导出一份，再把早的打卡挪到别的文件夹")
    folder.mkdir(parents=True, exist_ok=True)
    p = folder / DATA
    first = not p.exists()
    tmp = p.with_name(p.name + ".tmp")
    tmp.write_text(json.dumps(d, ensure_ascii=False, indent=1), encoding="utf-8")
    os.replace(tmp, p)
    if first:
        print(PRIVACY.format(dir=folder.name))


def check(text: str) -> None:
    """轻生、急症、人身安全：不保存，只给求助渠道（和工作台 crisis.py 的话一样）。"""
    hits = zy_life.red_flags(text)
    if not hits:
        return
    order = {"轻生": 0, "急症": 1, "人身安全": 2}
    lines = []
    for kind, word, _ in sorted(hits, key=lambda h: order.get(h[0], 9)):
        if kind == "轻生":
            i = text.find(word)
            lines.append(OTHER if i >= 0 and _OTHER.search(text[max(0, i - 20):i]) else SELF)
        elif kind == "急症":
            lines.append(EMERGENCY)
        else:
            lines.append(SAFETY)
    raise Crisis(lines)


def formal_note(text: str) -> None:
    if gc.formal(text):
        print(gc.FORMAL_TIP)


def _date(s: str | None, what: str) -> _dt.date | None:
    """接受 2026-11-20、11-20、今天、昨天。"""
    if not s:
        return None
    s = s.strip()
    now = gc.today()
    if s in ("今天", "today"):
        return now
    if s in ("昨天", "yesterday"):
        return now - _dt.timedelta(days=1)
    m = re.fullmatch(r"(\d{1,2})[-/.月](\d{1,2})日?", s)
    if m:
        try:
            return _dt.date(now.year, int(m.group(1)), int(m.group(2)))
        except ValueError:
            raise gc.UserError(f"{what}的日期不对，请检查一下") from None
    return gc.parse_date(s, what)


def _load_json(a) -> dict:
    if a.json:
        try:
            return json.loads(a.json)
        except json.JSONDecodeError as e:
            raise gc.UserError(f"--json 不是正确的 JSON：{e.msg}") from e
    path = Path(a.from_).expanduser()
    if not path.exists():
        raise gc.UserError(f"找不到文件：{path.name}")
    try:
        return json.loads(path.read_text(encoding="utf-8-sig"))
    except json.JSONDecodeError as e:
        raise gc.UserError(f"「{path.name}」不是正确的 JSON（第 {e.lineno} 行附近）：{e.msg}") from e


# ---------------------------------------------------------------- 输出

def _computed(d: dict, now: _dt.date) -> tuple[dict | None, dict | None, dict | None]:
    sch = pb = rh = None
    if d["plan"]:
        sch = gc.schedule(d["plan"], 0, now)
        pb = gc.plan_b(d["plan"], sch, now)
    if d["rhythm"]:
        rh = gc.rhythm(d["rhythm"], sch["focus"] if sch else None)
    return sch, pb, rh


def _write_files(folder: Path, d: dict, now: _dt.date) -> list[str]:
    import grad_media
    import zy_docx
    out = []
    sch, pb, rh = _computed(d, now)
    if d["plan"]:
        md = gc.plan_md(d["plan"], sch, pb, rh)
        (folder / "毕业倒排时间表.md").write_text(md, encoding="utf-8")
        zy_docx.md_to_docx(md, folder / "毕业倒排时间表.docx", kind="resume")
        out.append("毕业倒排时间表.docx（里程碑、Plan B" + ("、一周节奏" if rh else "") + "；同名 .md 是文字版）")
    if d["plan"] or d["day"] or d["week"]:
        grad_media.export_xlsx(d, d["plan"], now, folder / "毕业倒排与打卡.xlsx")
        out.append("毕业倒排与打卡.xlsx（" + ("里程碑、甘特图、" if d["plan"] else "") + "每天打卡、每周复盘）")
    return out


def _print_sched(sch: dict) -> None:
    print(f"【{sch['verdict']}】计划答辩 {gc.iso(sch['defense'])}")
    for x in sch["lines"]:
        print(f"- {x}")
    print("里程碑：")
    for m in sch["milestones"]:
        when = gc.iso(m["date"]) if m["date"] else "—"
        left = f"（{m['days']} 天后）" if m["status"] in ("soon", "ok") and m["days"] is not None else ""
        print(f"  {when}　{m['name']}　{STATUS[m['status']]}{left}")
    if sch["focus"]:
        print("现在这段时间该做的：" + "；".join(sch["focus"]))


# ---------------------------------------------------------------- 命令

def cmd_plan(a) -> int:
    folder = _dir(a)
    if a.template:
        print("计划的填写模板（一项一项问用户，不知道的可以不填，用默认值；填好存成 计划.json，再跑 plan --from 计划.json）：")
        print(json.dumps(TEMPLATE, ensure_ascii=False, indent=1))
        print(gc.DISCLAIMER)
        return 0
    d = load(folder)
    now = gc.today()
    if a.show:
        if not d["plan"]:
            raise gc.UserError(f"「{folder.name}」里还没有计划，先用 plan --from 计划.json 填一个")
        sch, pb, _ = _computed(d, now)
        _print_sched(sch)
        if pb["show"]:
            print("时间不够或比较紧，倒排表里有 Plan B（按期的最低路径、推迟一学期、最坏情况）。")
        return 0
    if not (a.from_ or a.json):
        raise gc.UserError("plan 要带 --from 计划.json 或 --json '{…}'；不知道怎么填先跑 plan --template")
    raw = _load_json(a)
    plan = gc.plan_entry(raw, now)
    check(gc.plan_text(plan))
    d["plan"] = plan
    save(folder, d)
    sch, pb, _ = _computed(d, now)
    _print_sched(sch)
    files = _write_files(folder, d, now)
    print(f"写好了（都在「{folder.name}」里）：")
    for f in files:
        print(f"- {f}")
    if pb["show"]:
        print("时间不够或比较紧：倒排表里写了 Plan B（按期的最低路径、推迟一学期后的新日子、最坏情况要问清的事）。" + gc.NOT_BLAME)
    if not d["rhythm"]:
        print("还可以排一张一周节奏表：rhythm --best am --rest sun --blocks 6 --fixed \"周一上午:组会\"")
    print(gc.DISCLAIMER)
    return 0


def _fixed(s: str | None) -> list[dict]:
    out = []
    for part in re.split(r"[,，;；\n]", s or ""):
        part = part.strip()
        if not part:
            continue
        m = re.fullmatch(r"(?:周|星期|礼拜)([一二三四五六日天])\s*(上午|早上|下午|晚上)\s*[:：]?\s*(.+)", part)
        if not m:
            raise gc.UserError(f"「{part}」看不懂，固定安排写成「周一上午:组会」这样，几个之间用逗号隔开")
        out.append({"day": DAY_CN[m.group(1)], "slot": SLOT_CN[m.group(2)], "label": m.group(3)})
    return out


def cmd_rhythm(a) -> int:
    folder = _dir(a)
    d = load(folder)
    r = gc.rhythm_entry({"best": a.best, "rest": a.rest, "blocks": a.blocks, "fixed": _fixed(a.fixed)})
    check("\n".join(x["label"] for x in r["fixed"]))
    d["rhythm"] = r
    save(folder, d)
    sch, _, rh = _computed(d, gc.today())
    print("一周节奏（" + "、".join(n for _, n in gc.SLOTS) + "）：")
    for i, day in enumerate(gc.DAYS):
        print(f"- {day}：" + " ｜ ".join(rh["grid"][i][s]["label"] for s in range(3)))
    print(f"排了 {rh['deep']} 个深度工作块。")
    for x in rh["notes"]:
        print(f"- {x}")
    if not sch:
        print("先用 plan 倒排一下，深度工作块里会写上这段时间该做的事。")
    files = _write_files(folder, d, gc.today())
    if files:
        print("已更新：" + "；".join(files))
    return 0


def _streak(dates: list[str], now: _dt.date) -> int:
    have, n, day = set(dates), 0, now
    if now.isoformat() not in have:
        day = now - _dt.timedelta(days=1)
    while day.isoformat() in have:
        n += 1
        day -= _dt.timedelta(days=1)
    return n


def cmd_day(a) -> int:
    folder = _dir(a)
    d = load(folder)
    now = gc.today()
    if a.remove:
        day = gc.iso(_date(a.remove, "要删的日期"))
        n = len(d["day"])
        d["day"] = [e for e in d["day"] if e["date"] != day]
        if n != len(d["day"]):
            save(folder, d)
        print(f"删掉了 {day} 的 {n - len(d['day'])} 条打卡。")
        return 0
    e = gc.day_entry({"date": _date(a.date, "日期"), "done": a.done, "stuck": a.stuck, "next": a.next,
                      "deep_h": a.deep, "holes": a.holes}, now)
    text = gc.day_text(e)
    check(text)
    again = any(x["date"] == e["date"] for x in d["day"])
    d["day"] = [x for x in d["day"] if x["date"] != e["date"]] + [e]
    save(folder, d)
    print(f"打好卡了（{e['date']}）" + ("，这天之前打过，已换成这次的。" if again else "。"))
    streak = _streak([x["date"] for x in d["day"]], now)
    if streak >= 2:
        print(f"已经连续打卡 {streak} 天。")
    if e.get("next"):
        print("明天坐下来先做：" + e["next"].split("\n")[0][:60])
    formal_note(text)
    return 0


def cmd_week(a) -> int:
    folder = _dir(a)
    d = load(folder)
    top3 = [x for x in re.split(r"[|｜\n]", a.top3 or "") if x.strip()]
    e = gc.week_entry({"week": _date(a.week, "这一周"), "best": a.best, "ask": a.ask, "top3": top3, "note": a.note}, gc.today())
    text = gc.week_text(e)
    check(text)
    d["week"] = [x for x in d["week"] if x["week"] != e["week"]] + [e]
    save(folder, d)
    print(f"这周（{e['week']} 起）的复盘保存好了。跑 review 出每周复盘和给导师的周报。")
    formal_note(text)
    return 0


def cmd_review(a) -> int:
    import zy_docx
    folder = _dir(a)
    d = load(folder)
    now = gc.today()
    week_of = _date(a.week, "这一周") or now
    ws = gc.iso(gc.week_start(week_of))
    saved = next((w for w in d["week"] if w["week"] == ws), None)
    rv = gc.review(d["day"], week_of, d["plan"], d["rhythm"], saved, now)
    print(f"这周（{rv['week']} ～ {rv['end']}）：打卡 {rv['checked']} 天，深度工作 {gc.fmt_n(rv['deep'])} 小时"
          + (f"（计划约 {gc.fmt_n(rv['target'])} 小时）" if rv["target"] >= 1 else "") + "。")
    if rv["holes"]:
        print("时间黑洞：" + "、".join(f"{h} {n} 天" for h, n in rv["holes"]))
    for x in rv["milestones"]:
        print(f"- 节点：{x}")
    for x in rv["tips"]:
        print(f"- 建议：{x}")
    if not rv["checked"] and not saved:
        print("这一周还没有打卡和复盘，没写文件。")
        return 0
    stamp = rv["week"].replace("-", "")
    out = []
    for name, md in ((f"每周复盘_{stamp}", gc.review_md(rv)), (f"周报_{stamp}", gc.report_md(rv))):
        (folder / f"{name}.md").write_text(md, encoding="utf-8")
        zy_docx.md_to_docx(md, folder / f"{name}.docx", kind="resume")
        out.append(name)
    print(f"写好了（都在「{folder.name}」里）：")
    print(f"- {out[0]}.docx / .md：自己看的，含时间黑洞和深度工作时长")
    print(f"- {out[1]}.docx / .md：给导师的，只有做了什么、遇到的问题、需要的支持、下周计划和节点，原话照用；【】里的要你自己补")
    if not saved:
        print("这周还没写复盘（最满意的事、要找人帮的、下周三件事），补上后周报更完整：week --best … --ask … --top3 \"…|…|…\"")
    return 0


def cmd_list(a) -> int:
    d = load(_dir(a))
    since = gc.iso(gc.today() - _dt.timedelta(days=a.days - 1))
    days = sorted([e for e in d["day"] if e["date"] >= since], key=lambda e: e["date"])
    print(f"最近 {a.days} 天：打卡 {len(days)} 天")
    for e in days:
        bits = [e["date"]] + [f"{k}：{e[f][:40]}" for k, f in (("做了", "done"), ("卡在", "stuck"), ("明天", "next")) if e.get(f)]
        if e.get("deep_h"):
            bits.append(f"深度工作 {gc.fmt_n(e['deep_h'])} 小时")
        if e.get("holes"):
            bits.append("黑洞：" + "、".join(e["holes"]))
        print("- " + "　".join(bits))
    weeks = sorted([w for w in d["week"] if w["week"] >= gc.iso(gc.week_start(_dt.date.fromisoformat(since)))], key=lambda w: w["week"])
    for w in weeks:
        print(f"- {w['week']} 这周的复盘：" + "；".join(x for x in [w.get("best"), "下周：" + "、".join(w["top3"]) if w.get("top3") else ""] if x))
    print("计划：" + ("有（plan --show 看倒排）" if d["plan"] else "还没有") + "；节奏表：" + ("有" if d["rhythm"] else "还没有"))
    return 0


def cmd_export(a) -> int:
    folder = _dir(a)
    d = load(folder)
    files = _write_files(folder, d, gc.today())
    if not files:
        raise gc.UserError(f"「{folder.name}」里还没有记录")
    print(f"写好了（都在「{folder.name}」里）：")
    for f in files:
        print(f"- {f}")
    return 0


def cmd_holes(_a) -> int:
    print("时间黑洞（打卡时用 --holes 写，几个用逗号隔开；请用户自己选，可以一个都不选）：")
    for h in gc.HOLES:
        print(f"- {h}：{gc.hole_tip(h)}")
    return 0


def cmd_doctor(_a) -> int:
    import importlib
    ok = True
    for mod, why in (("openpyxl", "Excel"), ("docx", "Word")):
        try:
            importlib.import_module(mod)
            print(f"  ✓ {mod}（{why}）")
        except ImportError:
            ok = False
            print(f"  ✗ 缺 {mod}（{why}）：请用技能说明里的 <运行> 方式执行")
    return 0 if ok else 2


def main(argv=None) -> int:
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except (AttributeError, ValueError):
            pass
    ap = argparse.ArgumentParser(prog="grad_tool.py", description="毕业倒排与每周复盘（全部在本机）")
    sub = ap.add_subparsers(dest="cmd", required=True)

    def p(name, **kw):
        x = sub.add_parser(name, **kw)
        x.add_argument("--dir", default="毕业计划", help="记录放在哪个文件夹（默认 ./毕业计划）")
        return x
    x = p("plan", help="倒排、Plan B")
    x.add_argument("--template", action="store_true")
    x.add_argument("--show", action="store_true")
    x.add_argument("--from", dest="from_")
    x.add_argument("--json")
    x = p("rhythm", help="一周节奏表")
    x.add_argument("--best", default="am")
    x.add_argument("--rest", default="sun")
    x.add_argument("--blocks", default=6)
    x.add_argument("--fixed")
    x = p("day", help="每天三行打卡")
    for k in ("done", "stuck", "next", "deep", "holes", "date", "remove"):
        x.add_argument("--" + k)
    x = p("week", help="这一周的复盘")
    for k in ("best", "ask", "top3", "note", "week"):
        x.add_argument("--" + k)
    x = p("review", help="每周复盘和给导师的周报")
    x.add_argument("--week")
    x = p("list", help="最近的打卡和复盘")
    x.add_argument("--days", type=int, default=14)
    p("export", help="重新写倒排表和 Excel")
    p("holes", help="时间黑洞的选项")
    p("doctor", help="检查运行环境")
    a = ap.parse_args(argv)
    try:
        return {"plan": cmd_plan, "rhythm": cmd_rhythm, "day": cmd_day, "week": cmd_week, "review": cmd_review,
                "list": cmd_list, "export": cmd_export, "holes": cmd_holes, "doctor": cmd_doctor}[a.cmd](a)
    except Crisis as c:
        for line in c.lines:
            print(f"⚠ {line}")
        print("（这条内容没有保存。这一轮只回上面的话，不做别的。）")
        return 3
    except gc.UserError as e:
        print(f"错误：{e}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.exit(main())
