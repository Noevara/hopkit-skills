"""情绪记录与自助练习：全部在本机做，不联网、不扣费。

  log      [--dir 情绪记录] --mood 4 --feels "焦虑60,疲惫" --event "…" --sleep 6.5 --tags 加班 --note "…"
           [--date 11-08 --time 21:30] | --from 日记.json | --remove 2026-11-08
  list     [--days 7]                          最近的记录（终端里看，不写文件）
  report   [--days 30] [--with-notes]          情绪趋势.png、情绪小结.md、情绪记录.xlsx、情绪记录摘要.docx
  thought  --questions | --traps                 打印想法记录要问的问题 / 思维误区清单
           --situation … --feels "焦虑80" --thought … [--for … --against … --friend … --balanced … --after "焦虑50"
           --traps-picked 读心术,往最坏处想 --action … --scene reject] | --from 想法.json | --blank 3
  scene    [reject|criticized|compare|impostor]   硕博场景包：不带参数列出四个场景，带参数打印这个场景的引导
  sleep    --bed 23:30 --latency 40 --wake 06:30 [--up 07:00 --awake 20 --nap 0 --quality 3 --date 11-08]
           | --from 睡眠.json | --tips | --remove 2026-11-08
  scale    phq9|gad7 --show | --answers 1,1,2,0,1,0,1,0,0 [--difficulty 1] [--date]
  practice breathe [--pattern 4-6|box|4-7-8 | --custom 4,0,6,0] [--minutes 3] | pmr | ground
  help                                         去哪里找人帮忙
  doctor                                       检查运行环境

退出码：0 完成；2 输入有问题（照提示改）；3 有危险信号（只给求助渠道，内容没保存）。
"""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import mood_core as mc  # noqa: E402
import mood_scene as ms  # noqa: E402

PRIVACY = ("记录只存在这台电脑的「{dir}」文件夹里，不上传、不联网。别人也能用这台电脑的话，注意文件夹放在哪；"
           "不想要了，直接删掉整个文件夹就行。")

HELP = [
    "去哪里找人帮忙",
    "",
    "- 现在就有危险（已经伤害了自己、准备伤害自己或别人）：拨打 110 或 120，或者马上去最近的医院急诊。",
    "- 有轻生的念头、想找人说说：拨打全国统一心理援助热线 12356，或者马上联系身边信任的人。",
    "- 看医生：精神专科医院（各地的精神卫生中心、精神病医院）、综合医院的精神心理科（有的叫心理科、心身医学科、医学心理科），"
    "睡不好的也可以挂睡眠门诊。挂号前可以在医院的公众号或 App 里查一下有没有这些科。",
    "- 是不是抑郁症、焦虑症，要不要吃药、能不能停药，都由医生当面评估决定。心理治疗要在医院做；找心理咨询机构时看清资质和收费。",
    "- 学生：学校的心理健康中心、心理老师；未满 18 岁的，请告诉家长或老师，一起去。",
    "- 上班的：可以问问单位有没有员工心理援助（EAP）。",
    "- 看医生时可以带上：「情绪记录摘要.docx」（用 report 生成）、最近的量表得分、在吃的药（药盒）。",
]


def _dir(a) -> Path:
    return Path(a.dir).expanduser()


def _save(folder: Path, d: dict) -> None:
    if mc.save(folder, d):
        print(PRIVACY.format(dir=folder.name))


def _load_json(p: str):
    path = Path(p).expanduser()
    if not path.exists():
        raise mc.UserError(f"找不到文件：{path.name}")
    try:
        data = json.loads(path.read_text(encoding="utf-8-sig"))
    except json.JSONDecodeError as e:
        raise mc.UserError(f"「{path.name}」不是正确的 JSON（第 {e.lineno} 行附近）：{e.msg}") from e
    if isinstance(data, dict):
        data = [data]
    if not isinstance(data, list):
        raise mc.UserError(f"「{path.name}」里应该是一个列表，每一项是一条记录")
    return data


def _thought_rows(d: dict) -> list[dict]:
    """导出 Word 时，做过场景的想法记录在标题上写「场景：被拒稿」。"""
    out = []
    for t in sorted(d["thoughts"], key=lambda t: t["date"]):
        nm = ms.name(t.get("scene", ""))
        out.append({**t, "time": (t["time"] + " · " if t.get("time") else "") + "场景：" + nm} if nm else t)
    return out


# ---------------------------------------------------------------- log / list

def cmd_log(a) -> int:
    folder = _dir(a)
    d = mc.load(folder)
    if a.remove:
        day = mc.parse_date(a.remove).isoformat()
        n = len(d["diary"])
        d["diary"] = [e for e in d["diary"] if e["date"] != day]
        if n == len(d["diary"]):
            print(f"{day} 没有情绪记录，没删任何东西。")
            return 0
        _save(folder, d)
        print(f"删掉了 {day} 的 {n - len(d['diary'])} 条情绪记录。")
        return 0
    if a.from_:
        raws = _load_json(a.from_)
        new = []
        for i, r in enumerate(raws, 1):
            if not isinstance(r, dict):
                raise mc.UserError(f"第 {i} 条不是一条记录")
            try:
                e = mc.diary_entry(r.get("date"), r.get("time"), r.get("mood"), r.get("feels"), r.get("event"),
                                   r.get("sleep_h", r.get("sleep")), r.get("tags"), r.get("note"))
            except mc.UserError as ex:
                raise mc.UserError(f"第 {i} 条：{ex}") from ex
            new.append(e)
    else:
        new = [mc.diary_entry(a.date, a.time, a.mood, a.feels, a.event, a.sleep, a.tags, a.note)]
    mc.check_flags(*(mc.entry_text(e) for e in new))
    keys = {json.dumps(e, sort_keys=True, ensure_ascii=False) for e in d["diary"]}
    added = [e for e in new if json.dumps(e, sort_keys=True, ensure_ascii=False) not in keys]
    d["diary"].extend(added)
    if added:
        _save(folder, d)
    skipped = len(new) - len(added)
    if len(new) == 1 and added:
        e = added[0]
        print(f"记好了：{e['date']}{' ' + e['time'] if e.get('time') else ''}，情绪分 {e['mood']}"
              + (f"，{mc.feels_text(e['feels'])}" if e.get("feels") else "") + "。")
    else:
        print(f"记了 {len(added)} 条" + (f"，{skipped} 条之前记过、没重复记" if skipped else "") + "。")
    days = mc.by_day(mc.window(d["diary"], 7))
    if days:
        print(f"最近 7 天记了 {len(days)} 天，每天情绪分平均 {mc.f1(sum(days.values()) / len(days))}。")
    low = mc.diary_summary(d, 14)
    if low.get("low14", 0) >= 7:
        print(f"最近 14 天里有 {low['low14']} 天情绪分在 3 分及以下。{mc.LOW_MOOD_DOCTOR}")
    return 0


def cmd_list(a) -> int:
    d = mc.load(_dir(a))
    es = sorted(mc.window(d["diary"], a.days), key=lambda e: (e["date"], e.get("time", "")))
    print(f"最近 {a.days} 天：情绪记录 {len(es)} 条")
    for e in es:
        bits = [f"{e['date']}{' ' + e['time'] if e.get('time') else ''}", f"情绪分 {e['mood']}"]
        if e.get("feels"):
            bits.append(mc.feels_text(e["feels"]))
        if e.get("sleep_h") is not None:
            bits.append(f"睡 {mc.f1(e['sleep_h'])} 小时")
        if e.get("tags"):
            bits.append("#" + " #".join(e["tags"]))
        if e.get("event"):
            bits.append(e["event"][:40] + ("…" if len(e["event"]) > 40 else ""))
        print("- " + "　".join(bits))
    sl = mc.window(d["sleep"], a.days)
    if sl:
        print(f"睡眠 {len(sl)} 晚")
        for r in sorted(sl, key=lambda r: r["date"]):
            print(f"- {r['date']}　{r['bed']} 上床，入睡 {r['latency_min']} 分钟，{r['wake']} 醒，睡着 {mc.hm(r['sleep_min'])}，效率 {r['efficiency']}%")
    th = mc.window(d["thoughts"], a.days)
    if th:
        print(f"想法记录 {len(th)} 张：" + "、".join(t["date"] for t in th))
    sc = mc.window(d["scales"], a.days)
    for r in sorted(sc, key=lambda r: r["date"]):
        print(f"- {r['date']} {mc.SCALES[r['scale']]['name']} {r['total']} 分（{r['range']}，{r['band']}）")
    return 0


# ---------------------------------------------------------------- report

def cmd_report(a) -> int:
    import mood_media as mm
    folder = _dir(a)
    d = mc.load(folder)
    if not any(d[k] for k in ("diary", "sleep", "scales", "thoughts")):
        raise mc.UserError(f"「{folder.name}」里还没有记录，先用 log 记几天")
    folder.mkdir(parents=True, exist_ok=True)
    png = folder / "情绪趋势.png"
    has_png = mm.trend_png(d, a.days, png)
    (folder / "情绪小结.md").write_text(mc.summary_md(d, a.days), encoding="utf-8")
    mm.export_xlsx(d, folder / "情绪记录.xlsx")
    mm.summary_docx(d, a.days, png if has_png else None, folder / "情绪记录摘要.docx", a.with_notes)
    if d["thoughts"]:
        mm.thoughts_docx(_thought_rows(d), folder / "想法记录.docx")
    print(f"写好了（都在「{folder.name}」里）：")
    if has_png:
        print(f"- 情绪趋势.png：最近 {a.days} 天每天的情绪分" + ("和睡眠" if d["sleep"] or any("sleep_h" in e for e in d["diary"]) else ""))
    print(f"- 情绪小结.md：每周平均、记得最多的情绪、睡眠和量表得分")
    print("- 情绪记录.xlsx：全部记录（情绪日记、想法记录、睡眠、自评量表各一页）")
    print("- 情绪记录摘要.docx：看医生时可以带的一份" + ("（含每天写的内容）" if a.with_notes else "（不含每天写的具体内容；要带上加 --with-notes）"))
    if d["thoughts"]:
        print("- 想法记录.docx：填过的想法记录")
    s = mc.diary_summary(d, a.days)
    if s["entries"]:
        print(f"最近 {a.days} 天记了 {s['logged_days']} 天，每天情绪分平均 {mc.f1(s['mean'])}（最低 {mc.f1(s['lo'])}，最高 {mc.f1(s['hi'])}）。")
        if s["low14"] >= 7:
            print(f"最近 14 天里有 {s['low14']} 天情绪分在 3 分及以下。{mc.LOW_MOOD_DOCTOR}")
    return 0


# ---------------------------------------------------------------- thought

def cmd_thought(a) -> int:
    import mood_media as mm
    folder = _dir(a)
    if a.questions:
        print("想法记录：一个一个问，原样问，不替用户回答。")
        for i, (_, q) in enumerate(mc.QUESTIONS, 1):
            print(f"{i}. {q}")
        return 0
    if a.traps_list:
        print("思维误区清单（请用户自己对照着勾，可以一个都不勾）：")
        for k, v in mc.TRAPS.items():
            print(f"- {k}：{v}")
        return 0
    if a.blank:
        folder.mkdir(parents=True, exist_ok=True)
        out = folder / "想法记录_空白表.docx"
        mm.thoughts_docx([], out, blank=max(1, min(a.blank, 20)))
        print(f"写好了：{folder.name}/{out.name}（{max(1, min(a.blank, 20))} 张空白表，可以打印出来手写）")
        return 0
    d = mc.load(folder)
    if a.from_:
        raws = _load_json(a.from_)
    else:
        raws = [{"date": a.date, "time": a.time, "situation": a.situation, "feels": a.feels, "thought": a.thought,
                 "evidence_for": a.for_, "evidence_against": a.against, "friend": a.friend, "balanced": a.balanced,
                 "feels_after": a.after, "traps": a.traps_picked, "action": a.action, "scene": a.scene}]
    new = []
    for i, r in enumerate(raws, 1):
        try:
            if not isinstance(r, dict):
                raise mc.UserError("不是一张想法记录")
            scene = r.get("scene") or ""
            if scene and scene not in ms.SCENES:
                raise mc.UserError(f"没有「{scene}」这个场景，可选：{'、'.join(ms.SCENES)}")
            t = mc.thought_entry(r)
            if scene:
                t["scene"] = scene
            new.append(t)
        except mc.UserError as ex:
            raise mc.UserError(f"第 {i} 张：{ex}" if len(raws) > 1 else str(ex)) from ex
    mc.check_flags(*(mc.thought_text(t) for t in new))
    d["thoughts"].extend(new)
    _save(folder, d)
    mm.thoughts_docx(_thought_rows(d), folder / "想法记录.docx")
    for t in new:
        missing = [q for k, q in mc.QUESTIONS if k not in ("situation", "feels", "thought")
                   and not t.get(k)]
        nm = ms.name(t.get("scene", ""))
        print(f"记好了一张想法记录（{t['date']}" + (f"，{nm}" if nm else "") + "）。"
              + (f"情绪前后：{'；'.join(mc.feel_change(t))}。" if mc.feel_change(t) else ""))
        if missing:
            print(f"还空着 {len(missing)} 栏，想补的话可以接着问：" + " / ".join(missing))
        if nm and len(new) == 1:
            sc = ms.SCENES[t["scene"]]
            if sc.get("next"):
                print("下一步可以做的：" + sc["next"])
            print(sc["close"])
    print(f"全部想法记录在：{folder.name}/想法记录.docx")
    return 0


# ---------------------------------------------------------------- scene

def _quote(xs: list[str]) -> str:
    return "".join(f"「{x}」" for x in xs)


def cmd_scene(a) -> int:
    if not a.key:
        print(ms.INTRO)
        for k, s in ms.SCENES.items():
            print(f"- {s['name']}（{k}）：{s['intro']}")
        print("用户选好以后，跑 scene <场景> 看这个场景的引导。")
        return 0
    s = ms.SCENES.get(a.key)
    if not s:
        names = "、".join(f"{v['name']}（{k}）" for k, v in ms.SCENES.items())
        raise mc.UserError(f"没有「{a.key}」这个场景，可选：{names}")
    hints = s["hints"]
    q = dict(mc.QUESTIONS)
    print(f"【{s['name']}】{s['intro']}")
    print("")
    print("先说给用户听的几件事（原样说）：")
    for x in s["facts"]:
        print(f"- {x}")
    print("")
    print("然后按想法记录的 8 个问题一次问一个，每问后面带上括号里的提示；例子只是参考，用户选了哪句、改成什么样就记哪句：")
    print(f"1. {q['situation']}（{s['situation']}）")
    print(f"2. {q['feels']}（这种时候常见的情绪：{'、'.join(s['feels'])}）")
    print(f"3. {q['thought']}（常见的想法：{_quote(s['thoughts'])}）")
    print(f"4. {q['evidence_for']}（{hints.get('evidence_for', '')}）")
    print(f"5. {q['evidence_against']}（{hints.get('evidence_against', '')}）")
    print(f"6. {q['friend']}（{hints.get('friend', '')}。好朋友可能会说：{_quote(s['friend'])}）")
    print(f"7. {q['balanced']}（{hints.get('balanced', '')}。先请用户自己想；想不出来，再给这几个例子让他挑或改："
          f"{_quote(s['balanced'])}）")
    print(f"8. {q['feels_after']}")
    print("")
    print(f"问完第 7 问，可以请用户对照思维误区清单自己勾（thought --traps），这个场景里常见的是：{'、'.join(s['traps'])}。不替他勾。")
    print(f"最后问一句接下来想做哪件小事（记进 --action），可以给这几个选：{_quote(s['actions'])}")
    print(f"记的时候加 --scene {a.key}。")
    print("")
    print(ms.DOCTOR)
    return 0


# ---------------------------------------------------------------- sleep

def cmd_sleep(a) -> int:
    if a.tips:
        print("睡个好觉的习惯（挑两三条先做，坚持两周再看）：")
        for i, t in enumerate(mc.SLEEP_TIPS, 1):
            print(f"{i}. {t}")
        print(mc.SLEEP_DOCTOR)
        return 0
    folder = _dir(a)
    d = mc.load(folder)
    if a.remove:
        day = mc.parse_date(a.remove).isoformat()
        n = len(d["sleep"])
        d["sleep"] = [r for r in d["sleep"] if r["date"] != day]
        if n != len(d["sleep"]):
            _save(folder, d)
        print(f"删掉了 {day} 的 {n - len(d['sleep'])} 条睡眠记录。")
        return 0
    if a.from_:
        rows = []
        for i, r in enumerate(_load_json(a.from_), 1):
            try:
                rows.append(mc.sleep_entry(r.get("date"), r.get("bed"), r.get("latency"), r.get("wake"), r.get("up"),
                                           r.get("awake"), r.get("nap"), r.get("quality"), r.get("asleep")))
            except mc.UserError as ex:
                raise mc.UserError(f"第 {i} 条：{ex}") from ex
    else:
        rows = [mc.sleep_entry(a.date, a.bed, a.latency, a.wake, a.up, a.awake, a.nap, a.quality, a.asleep)]
    have = {r["date"]: i for i, r in enumerate(d["sleep"])}
    replaced = 0
    for r in rows:
        if r["date"] in have:
            d["sleep"][have[r["date"]]] = r
            replaced += 1
        else:
            have[r["date"]] = len(d["sleep"])
            d["sleep"].append(r)
    _save(folder, d)
    if len(rows) == 1:
        r = rows[0]
        print(f"记好了（{r['date']} 早上起床的这一晚）：在床上 {mc.hm(r['in_bed_min'])}，睡着 {mc.hm(r['sleep_min'])}，"
              f"入睡用 {r['latency_min']} 分钟，半夜醒着 {r['awake_min']} 分钟；睡着的时间占在床上时间的 {r['efficiency']}%。"
              + ("（这天之前记过，已换成这次的）" if replaced else ""))
    else:
        print(f"记了 {len(rows)} 晚" + (f"，其中 {replaced} 晚之前记过、已换成这次的" if replaced else "") + "。")
    ss = mc.sleep_summary(d["sleep"], 14)
    if ss and ss["nights"] >= 3:
        print(f"最近 14 天记了 {ss['nights']} 晚：平均睡着 {mc.hm(ss['sleep'])}，入睡 {mc.hm(ss['latency'])}，效率 {ss['eff']}%；"
              f"入睡或半夜醒着超过 30 分钟的 {ss['hard']} 晚。")
        if ss["hard"] >= 3 * max(1, ss["nights"] // 7) and ss["hard"] >= 3:
            print(mc.SLEEP_DOCTOR)
    return 0


# ---------------------------------------------------------------- scale

def cmd_scale(a) -> int:
    key = mc.scale_key(a.scale)
    sc = mc.SCALES[key]
    if a.show or not a.answers:
        print(f"{sc['full']}　请原样逐题展示给用户，不改写、不解释题目，让用户自己选。")
        print(sc["stem"])
        print("每题选一个：" + "　".join(f"{i} {o}" for i, o in enumerate(mc.OPTS)))
        for i, q in enumerate(sc["items"], 1):
            print(f"{i}. {q}")
        if sc["difficulty"]:
            print("最后一题（不计分）：如果你选出以上任何问题，这些问题对你的工作、处理家中事务或与人相处时来说造成多大困难？")
            print("　" + "　".join(f"{i} {o}" for i, o in enumerate(mc.DIFFICULTY)))
        print(mc.COPYRIGHT)
        return 0
    ans = mc.parse_answers(key, a.answers)
    r = mc.score(key, ans, mc.parse_difficulty(a.difficulty), a.date)
    folder = _dir(a)
    d = mc.load(folder)
    prev = max((x for x in d["scales"] if x["scale"] == key and x["date"] < r["date"]), key=lambda x: x["date"], default=None)
    d["scales"] = [x for x in d["scales"] if not (x["scale"] == key and x["date"] == r["date"])] + [r]
    _save(folder, d)
    if key == "phq9" and ans[8] > 0:
        print(f"⚠ 第 9 题（想到自己最好去死或者自残）选了「{mc.OPTS[ans[8]]}」。")
        print(f"⚠ 轻生：{mc.CRISIS}")
        print("（得分已经存好。这一轮只回上面那句求助的话，不报分数、不做别的。）")
        return 3
    for line in mc.score_lines(r, prev):
        print(line)
    return 0


# ---------------------------------------------------------------- practice / help / doctor

def cmd_practice(a) -> int:
    import mood_media as mm
    folder = _dir(a) / "练习"
    folder.mkdir(parents=True, exist_ok=True)
    if a.kind == "breathe":
        if not 1 <= a.minutes <= 20:
            raise mc.UserError("练习时长写 1～20 分钟")
        steps = None
        if a.custom:
            parts = [p for p in a.custom.replace("，", ",").replace("-", ",").split(",") if p.strip()]
            try:
                nums = [int(p) for p in parts]
            except ValueError as e:
                raise mc.UserError("自定节奏写 4 个秒数：吸气,屏住,呼气,屏住（不屏住写 0），如 4,0,6,0") from e
            if len(nums) != 4 or nums[0] < 2 or nums[2] < 2 or max(nums) > 10:
                raise mc.UserError("自定节奏写 4 个秒数：吸气,屏住,呼气,屏住；吸气和呼气 2～10 秒，屏住 0～10 秒")
            steps = [(w, s, k) for (w, k), s in zip((("吸气", "in"), ("屏住", "hold"), ("呼气", "out"), ("屏住", "hold0")), nums) if s]
            name = "custom-" + "-".join(map(str, nums))
        else:
            if a.pattern not in mm.BREATH:
                raise mc.UserError(f"呼吸节奏可选：{'、'.join(mm.BREATH)}，或者用 --custom 自己定")
            name = a.pattern
        out = folder / f"呼吸练习_{name}.html"
        title = mm.breath_html(a.pattern, a.minutes, out, steps)
        print(f"写好了：{out}（{title}，{a.minutes:g} 分钟）。用浏览器打开，点「开始」，跟着圆圈呼吸：变大时吸气，变小时呼气。")
        print(mm.BREATH_SAFE)
        return 0
    out = folder / {"pmr": "肌肉放松.html", "ground": "回到当下_54321.html"}.get(a.kind, "x.html")
    title = mm.steps_html(a.kind, out)
    print(f"写好了：{out}（{title}）。用浏览器打开，点「开始」，跟着页面做。")
    if a.kind == "pmr":
        print(mm.PMR_SAFE)
    return 0


def cmd_help(_a) -> int:
    print("\n".join(HELP))
    return 0


def cmd_doctor(_a) -> int:
    import importlib
    ok = True
    for mod, why in (("openpyxl", "Excel"), ("docx", "Word"), ("PIL", "趋势图")):
        try:
            importlib.import_module(mod)
            print(f"  ✓ {mod}（{why}）")
        except ImportError:
            ok = False
            print(f"  ✗ 缺 {mod}（{why}）：请用技能说明里的 <运行> 方式执行")
    if ok:
        import mood_media as mm
        print("  ✓ 趋势图有中文字体" if mm._cjk_font(20) else "  ⚠ 没找到中文字体：趋势图上的标题改用英文，其他照常")
    return 0 if ok else 2


# ---------------------------------------------------------------- main

def main(argv=None) -> int:
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except (AttributeError, ValueError):
            pass
    ap = argparse.ArgumentParser(prog="mood_tool.py", description="情绪记录与自助练习（全部在本机）")
    sub = ap.add_subparsers(dest="cmd", required=True)

    def p(name, **kw):
        x = sub.add_parser(name, **kw)
        x.add_argument("--dir", default="情绪记录", help="记录放在哪个文件夹（默认 ./情绪记录）")
        return x
    x = p("log", help="记一条情绪日记")
    x.add_argument("--mood")
    x.add_argument("--feels")
    x.add_argument("--event")
    x.add_argument("--sleep")
    x.add_argument("--tags")
    x.add_argument("--note")
    x.add_argument("--date")
    x.add_argument("--time")
    x.add_argument("--from", dest="from_")
    x.add_argument("--remove")
    x = p("list", help="看最近的记录")
    x.add_argument("--days", type=int, default=7)
    x = p("report", help="趋势图、小结、导出")
    x.add_argument("--days", type=int, default=30)
    x.add_argument("--with-notes", action="store_true")
    x = p("thought", help="想法记录")
    x.add_argument("--questions", action="store_true")
    x.add_argument("--traps", dest="traps_list", action="store_true")
    x.add_argument("--blank", type=int, default=0)
    for k in ("situation", "feels", "thought", "friend", "balanced", "after", "action", "date", "time"):
        x.add_argument("--" + k)
    x.add_argument("--for", dest="for_")
    x.add_argument("--against")
    x.add_argument("--traps-picked")
    x.add_argument("--scene")
    x.add_argument("--from", dest="from_")
    x = p("scene", help="硕博场景包")
    x.add_argument("key", nargs="?", default="")
    x = p("sleep", help="睡眠记录和好习惯")
    for k in ("bed", "latency", "asleep", "wake", "up", "awake", "nap", "quality", "date", "remove"):
        x.add_argument("--" + k)
    x.add_argument("--tips", action="store_true")
    x.add_argument("--from", dest="from_")
    x = p("scale", help="PHQ-9 / GAD-7 自评")
    x.add_argument("scale")
    x.add_argument("--show", action="store_true")
    x.add_argument("--answers")
    x.add_argument("--difficulty")
    x.add_argument("--date")
    x = p("practice", help="呼吸、肌肉放松、回到当下的练习网页")
    x.add_argument("kind", choices=["breathe", "pmr", "ground"])
    x.add_argument("--pattern", default="4-6")
    x.add_argument("--custom")
    x.add_argument("--minutes", type=float, default=3)
    p("help", help="去哪里找人帮忙")
    p("doctor", help="检查运行环境")
    a = ap.parse_args(argv)
    try:
        return {"log": cmd_log, "list": cmd_list, "report": cmd_report, "thought": cmd_thought, "scene": cmd_scene, "sleep": cmd_sleep,
                "scale": cmd_scale, "practice": cmd_practice, "help": cmd_help, "doctor": cmd_doctor}[a.cmd](a)
    except mc.Crisis as c:
        for kind, _, msg in c.hits:
            print(f"⚠ {kind}：{msg}")
        print("（这条内容没有保存。这一轮只回上面的话，不做别的。）")
        return 3
    except mc.UserError as e:
        print(f"错误：{e}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.exit(main())
