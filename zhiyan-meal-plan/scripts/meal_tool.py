"""家庭菜谱与买菜清单：按家里每个人的情况排一周菜，算份量，出买菜清单。

  plan --json 家庭.json [--out 菜谱] [--days 7] [--start 2026-11-09] [--seed 1] [--prices 价格.csv] [--avoid 菜名,…]
        排一周菜：一周菜谱.xlsx、菜谱.docx、买菜清单.html、计划.json、菜谱说明.md
  swap --state 菜谱/计划.json --day 3 --meal 晚餐 --dish 清蒸鲈鱼 [--to 番茄炒蛋 | --auto]
        换掉某一天的某道菜，重算份量和买菜钱，报差价
  dishes --json 家庭.json [--q 关键词] [--role 荤] [--meal 晚餐]
        看菜库里哪些菜能排、哪些被排除、为什么
  prices --out 价格.csv
        导出参考价，按当地行情改完用 --prices 传回来
  doctor
        查依赖和菜库（不联网）

退出码 0 正常（可能带 ⚠），2 有条件凑不齐（菜不够、超预算、自己的菜没过检查），由用户决定，1 输入写错或不在范围内。
AI 只读 .md 和 .json；能量、份量、克数、钱都由脚本算。
"""
from __future__ import annotations

import argparse
import datetime as _dt
import json
import os
import random
import sys
import time
from collections import defaultdict
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import meal_core as mc  # noqa: E402

XLSX, DOCX, HTML = "一周菜谱.xlsx", "菜谱.docx", "买菜清单.html"
STATE, MD, CHECK_MD = "计划.json", "菜谱说明.md", "核对清单.md"
FILES = f"{XLSX}、{DOCX}、{HTML}、{MD}"
WEEK = "一二三四五六日"
MEAL_ORDER = {m: i for i, m in enumerate(mc.MEALS)}


class UserError(Exception):
    pass


def _disclaimer() -> str:
    try:
        import zy_life
        return zy_life.disclaimer("meal")
    except Exception:  # noqa: BLE001
        return "菜谱和份量是按你填的信息和公开的膳食指南估算的，不是医疗或营养治疗方案。"


def system_today() -> _dt.date:
    """这台电脑的今天。AI 有时自己在命令前加 TZ=America/Los_Angeles，差出一天；TZ 和电脑设的时区不一样时按电脑的。"""
    tz = os.environ.get("TZ")
    if not tz:
        return _dt.date.today()
    try:
        if os.name == "nt":
            import ctypes
            st = (ctypes.c_ushort * 8)()
            ctypes.windll.kernel32.GetLocalTime(st)
            day, name = _dt.date(st[0], st[1], st[3]), ""
        else:
            from zoneinfo import ZoneInfo
            real = os.path.realpath("/etc/localtime")
            name = real.split("zoneinfo/", 1)[1]
            day = _dt.datetime.now(ZoneInfo(name)).date()
    except Exception:  # noqa: BLE001
        return _dt.date.today()
    if day != _dt.date.today():
        print(f"注意：命令里设了 TZ={tz}，日期仍按这台电脑的时区{f'（{name}）' if name else ''}算，今天是 {day}。"
              "这台电脑的日期就是用户的今天，菜谱照常可用，不用再改时区，也不用跟用户提时区。")
    return day


def read_json(path, what: str = "文件"):
    p = Path(path).expanduser()
    if not p.exists():
        raise UserError(f"找不到{what}：{p.name}")
    try:
        doc = json.loads(p.read_text(encoding="utf-8-sig"))
    except json.JSONDecodeError as e:
        raise UserError(f"{p.name} 不是合法的 JSON（第 {e.lineno} 行第 {e.colno} 列附近：{e.msg}）") from None
    if not isinstance(doc, dict):
        raise UserError(f"{p.name} 最外层要是 {{ }}")
    return doc


def pdate(v, what: str) -> _dt.date:
    s = str(v or "").strip()
    try:
        return _dt.date.fromisoformat(s[:10])
    except ValueError:
        raise UserError(f"{what}写成 2026-11-09 这样（现在是「{v}」）") from None


def _library_map(fam) -> dict:
    out = {d.name: d for d in mc.library().dishes}
    for d in mc.own_dishes(fam)[0]:
        out[d.name] = d
    return out


def _money(v: float) -> str:
    return f"{v:.0f}" if abs(v - round(v)) < 0.01 else f"{v:.2f}"


def _pct(got: float, want: float) -> int:
    return int(round(got / want * 100)) if want else 0


# ---------------------------------------------------------------- 计划

def build(doc: dict, today: _dt.date, start: _dt.date, ndays: int, seed: int,
          prices=None, avoid=(), label: str = "家庭.json"):
    fam = mc.load_doc(doc, today, label)
    f = mc.make_filters(fam, avoid)
    pool = mc.Pool(fam, f)
    days, fit = mc._search(fam, pool, f, random.Random(seed), start, ndays, prices)
    return fam, f, pool, days, fit


def _short(plan: dict, fam, ndays: int) -> list:
    """凑不齐的地方：一条条列出来，让用户决定改哪个。"""
    out = []
    for m in plan["成员"]:
        q = m["食物量"]
        low = [(k, v) for k, v in q.items() if v[1] and v[0] < v[1] * ndays * 0.8]
        if "畜禽肉" in q and "鱼虾" in q:
            # 畜禽肉和鱼虾都是动物性食物，鱼虾排得多、肉少一点不算没吃够，不报这一条。
            meat, sea = q["畜禽肉"], q["鱼虾"]
            if meat[0] + sea[0] >= (meat[1] + sea[1]) * ndays * 0.8:
                low = [(k, v) for k, v in low if k != "畜禽肉"]
        if low:
            out.append(f"{m['称呼']}的" + "、".join(
                f"{k}少（一周 {v[0]:g} 克，目标 {v[1] * ndays:g} 克）" for k, v in low))
    for m in plan["成员"]:
        for name, ok, desc in m["周检查"]:
            if not ok:
                out.append(f"{m['称呼']}：{name}——{desc}")
    return out


def cmd_plan(a) -> int:
    today = system_today()
    doc = read_json(a.json, "家庭.json")
    ndays = int(a.days)
    if not 1 <= ndays <= 7:
        raise UserError("--days 写 1～7 之间的整数")
    start = pdate(a.start, "--start") if a.start else today
    if (today - start).days > 0:
        print(f"注意：开始日期 {start} 已经过去，改从今天 {today} 开始排。"
              "这台电脑的今天就是用户的今天，你知道的日期跟它差一天也按这个排，"
              "不用改日期、不用加 TZ、也不用另写脚本。")
        start = today
    avoid = [x.strip() for x in (a.avoid or "").replace("，", ",").split(",") if x.strip()]
    prices = mc.read_prices(a.prices) if a.prices else None

    t0 = time.time()
    fam, f, pool, days, fit = build(doc, today, start, ndays, int(a.seed), prices, avoid,
                                    Path(a.json).name)
    plan = mc.plan(fam, days, prices, int(a.seed), fit)
    out = Path(a.out)
    out.mkdir(parents=True, exist_ok=True)
    lib = _library_map(fam)
    write_xlsx(out / XLSX, fam, plan, lib)
    write_docx(out / DOCX, fam, plan)
    (out / HTML).write_text(write_html(fam, plan), encoding="utf-8")
    md = mc.plan_md(fam, plan)
    (out / MD).write_text(md, encoding="utf-8")
    state = {**plan, "家庭": doc, "今天": today.isoformat(), "避开": avoid, "价格": prices or {},
             "格子": _cells(days)}
    (out / STATE).write_text(json.dumps(state, ensure_ascii=False, indent=1), encoding="utf-8")

    bad = list(pool.own_bad)
    for note in fam.notes:
        print(f"注意：{note}")
    check = []
    if bad or fam.notes:
        check = [f"- 自己的菜「{n}」没排：{r}" for n, r in bad] + [f"- {n}" for n in fam.notes]
        (out / CHECK_MD).write_text("# 要看一下的\n\n" + "\n".join(check) + "\n", encoding="utf-8")

    _report(plan, fam, pool, ndays, start, out, time.time() - t0)
    md_issues = _check_md(md)
    problems = _problems(plan, fam, pool, ndays)
    if md_issues:
        print("⚠ 菜谱说明里有要改的写法，见上面的行号")
        problems = True
    if check:
        print(f"⚠ 有 {len(check)} 条要用户决定的，写在 {out}/{CHECK_MD} 里")
    return 2 if problems or check else 0


def _problems(plan: dict, fam, pool, ndays: int) -> bool:
    hard = False
    cap = mc.budget_total(fam)
    if cap and plan["买菜"]["总计"] > cap:
        print(f"⚠ 一周买菜约 {_money(plan['买菜']['总计'])} 元，超过全家的预算 {_money(cap)} 元："
              "可以少排几道贵的菜（plan 加 --avoid）、按当地菜价改参考价（prices），或者把预算调上去。")
        hard = True
    rep = _repeats(plan)
    if rep > max(1, ndays - 2):
        print(f"⚠ 午饭晚饭有 {rep} 次重样：能排的菜不够 {ndays} 天不重样（忌口、过敏写得多时常见），"
              "可以少排几天（--days），或者放宽几样忌口。")
        hard = True
    if plan["做饭分钟"] > fam.cook_min:
        print(f"⚠ 工作日的早晚饭里，最费时的一道要 {plan['做饭分钟']} 分钟，超过你写的 {fam.cook_min} 分钟："
              "可以换成蒸、煮、凉拌的菜。")
        hard = True
    return hard


def _repeats(plan: dict) -> int:
    """午晚餐重样的次数（同一天里同一道菜算一次）。带饭是前一天晚饭多做的那份，不算重样。"""
    cnt = defaultdict(int)
    for d in plan["每日"]:
        names = set()
        for r in d["明细"]:
            if r["餐"] in ("午餐", "晚餐") and not r.get("带饭"):
                names.add(r["菜"])
        for n in names:
            cnt[n] += 1
    return sum(v - 1 for v in cnt.values() if v > 1)


def _report(plan: dict, fam, pool, ndays: int, start, out: Path, sec: float) -> None:
    days = plan["每日"]
    end = start + _dt.timedelta(days=ndays - 1)
    span = f"{start} 到 {end}" if ndays > 1 else str(start)
    dishes = {r["菜"] for d in days for r in d["明细"]}
    print(f"排好了：{span}，{ndays} 天 {len(dishes)} 道菜，"
          f"买菜约 {_money(plan['买菜']['总计'])} 元（{len(plan['买菜']['项'])} 样，分 {plan['买菜']['趟数']} 趟）。")
    for m in plan["成员"]:
        got = m["一周平均"]
        print(f"  {m['称呼']}（{m['情况']}）：一天约 {got} 千卡，目标 {m['能量目标']}（{_pct(got, m['能量目标'])}%）")
    short = _short(plan, fam, ndays)
    for s in short:
        print(f"⚠ {s}")
    if plan["提醒"]:
        print(f"  说明里有 {len(plan['提醒'])} 条要提醒的，见 {MD}")
    print(f"写到 {out}/：{FILES}（AI 只读 {MD}；计划.json 是换菜用的）")
    print(f"用了 {sec:.1f} 秒。")


def _check_md(md: str) -> list:
    try:
        import zy_life
        issues = zy_life.check_text(md, "meal")
    except Exception:  # noqa: BLE001
        return []
    for i in issues:
        print(f"⚠ {MD} 第 {i.line} 行：{i.why}（{i.frag}）→ {i.fix}")
    return issues


# ---------------------------------------------------------------- 换菜

def _cells(days) -> list:
    """每天每顿排了哪几道菜，换菜时照这个还原，不重新搜（重新搜会把上一次换的菜换回去）。"""
    return [[[x.meal, x.boxed, list(x.eaters), [d.name for d in x.dishes]] for x in d.sits]
            for d in days]


def restore(st: dict):
    """按计划.json 还原出 plan 时（或上一次换菜后）的那几天。"""
    today = pdate(st["今天"], "计划.json 的今天")
    start = pdate(st["开始"], "计划.json 的开始")
    ndays = int(st["天数"])
    prices = st.get("价格") or None
    avoid = st.get("避开") or ()
    cells = st.get("格子")
    if not cells or len(cells) != ndays:
        fam, f, pool, days, fit = build(st["家庭"], today, start, ndays, int(st["种子"]), prices,
                                        avoid, "计划.json")
        return fam, pool, days, prices
    fam = mc.load_doc(st["家庭"], today, "计划.json")
    f = mc.make_filters(fam, avoid)
    pool = mc.Pool(fam, f)
    by = {d.name: d for v in pool.by_role.values() for d in v}
    days = []
    for i, day_cells in enumerate(cells):
        day = mc.Day(start + _dt.timedelta(days=i), i)
        for meal, boxed, eaters, names in day_cells:
            miss = [n for n in names if n not in by]
            if miss:
                raise UserError(f"计划.json 里的「{miss[0]}」现在排不了了（家庭.json 或菜库改过），"
                                "请重新跑 plan")
            day.sits.append(mc.Sitting(meal, [by[n] for n in names], eaters, bool(boxed)))
        mc._resit(day, fam)
        days.append(day)
    return fam, pool, days, prices


def cmd_swap(a) -> int:
    st = read_json(a.state, "计划.json")
    for k in ("家庭", "今天", "开始", "天数", "种子"):
        if k not in st:
            raise UserError(f"{Path(a.state).name} 里没有「{k}」，要用 plan 生成的计划.json")
    ndays = int(st["天数"])
    day = int(a.day)
    if not 1 <= day <= ndays:
        raise UserError(f"--day 写 1～{ndays}（这份计划是 {ndays} 天）")
    fam, pool, days, prices = restore(st)
    before = mc.shopping(fam, days, prices)["总计"]
    i = day - 1
    sits = [s for s in days[i].sits if s.meal == a.meal]
    if not sits:
        names = "、".join(dict.fromkeys(s.meal for s in days[i].sits))
        raise UserError(f"第 {day} 天没有「{a.meal}」，这天有：{names}")
    hit = [s for s in sits if any(d.name == a.dish for d in s.dishes)]
    if not hit:
        names = "、".join(dict.fromkeys(d.name for s in sits for d in s.dishes))
        raise UserError(f"第 {day} 天的{a.meal}没有「{a.dish}」，这天有：{names}")
    sit = hit[0]
    note = ""
    if sit.boxed:
        # 带饭的菜是前一天晚饭多做的那份，换要换前一天的晚饭，带饭跟着变。
        prev = [s for s in days[i - 1].sits if s.meal == "晚餐"] if i > 0 else []
        prev = [s for s in prev if any(d.name == a.dish for d in s.dishes)]
        if not prev:
            raise UserError(f"第 {day} 天带的「{a.dish}」不是前一天晚饭做的，换不了；"
                            "可以 plan 加 --avoid 重排")
        i, sit = i - 1, prev[0]
        note = f"带饭的菜是前一天晚饭多做的，换的是第 {day - 1} 天晚饭的「{a.dish}」，第 {day} 天带的跟着换。"
    target = days[i]
    old = [d for d in sit.dishes if d.name == a.dish][0]
    # 这道菜第二天要带的，换上的也得适合带饭。
    nxt_box = []
    if sit.meal == "晚餐" and i + 1 < len(days):
        nxt_box = [s for s in days[i + 1].sits if s.boxed]
    in_box = bool(nxt_box) and any(d.name == old.name for d in nxt_box[0].dishes)
    used = {d.name for dd in days for s in dd.sits for d in s.dishes}
    cands = [d for d in pool.get(old.role, sit.meal) if d.name != old.name]
    affected = [sit] + (nxt_box[:1] if in_box else [])

    def liver_over(new):
        """换上 new 以后，一周的肝血次数超了的人：[(称呼, 次数, 最多)]。"""
        if new.liver100 <= 0:
            return []
        out = []
        for mi, m in enumerate(fam.members):
            if m.profile == "不在范围":
                continue
            n = 0
            for dd in days:
                for s in dd.sits:
                    if mi not in s.eaters:
                        continue
                    ds = [new if (s in affected and d.name == old.name) else d for d in s.dishes]
                    n += any(d.liver100 > 0 for d in ds)
            if n > mc.liver_max(m):
                out.append((m.name, n, mc.liver_max(m)))
        return out

    if a.to:
        pick = [d for d in cands if d.name == a.to]
        if not pick:
            why = pool.reasons.get(a.to)
            if why:
                raise UserError(f"「{a.to}」不能排：{why}")
            if a.to not in mc.library().by_name:
                raise UserError(f"菜库里没有「{a.to}」，用 dishes 子命令查一下能排哪些")
            if a.to == old.name:
                raise UserError(f"第 {day} 天的{a.meal}已经是「{a.to}」")
            raise UserError(f"「{a.to}」不是{sit.meal}能排的{old.role}，换一道同类的")
        new = pick[0]
        if in_box and not new.box_ok:
            raise UserError(f"「{old.name}」第 {i + 2} 天中午要带饭，「{a.to}」不适合带饭"
                            "（凉菜、汤、炸的、绿叶菜多的放到第二天不好吃也不安全），换一道适合带饭的，"
                            "或者用 --auto")
        over = liver_over(new)
        if over:
            who, n, cap = over[0]
            raise UserError(f"「{a.to}」用的是动物肝脏或血，换上以后{who}这一周要吃 {n} 次（一周最多 {cap} 次），"
                            "换一道别的，或者用 --auto")
    else:
        pool_c = [d for d in cands if d.box_ok] if in_box else cands
        pool_c = [d for d in pool_c if not liver_over(d)]
        pool_c = mc._loss_cut(fam, sit.eaters, pool_c)[0] if pool_c else pool_c
        fresh =[d for d in pool_c if d.name not in used] or pool_c
        if not fresh:
            raise UserError(f"「{old.role}」里没有别的能换的菜了")
        rest = [x for x in sit.dishes if x is not old]
        new = min(fresh, key=lambda d: (mc._sit_fit(fam, mc.Sitting(sit.meal, [d] + rest, sit.eaters,
                                                                    sit.boxed)), d.name))
    k = list(sit.dishes).index(old)
    if not mc._swap_in(fam, days, i, sit, k, new):
        raise UserError(f"换成「{new.name}」后这一顿分不出份量（或第二天带饭凑不齐），换一道别的试试")
    fit = mc._week_score(fam, days, mc.shopping(fam, days, prices))[1]
    plan = mc.plan(fam, days, prices, int(st["种子"]), fit)
    after = plan["买菜"]["总计"]
    out = Path(a.state).parent
    lib = _library_map(fam)
    write_xlsx(out / XLSX, fam, plan, lib)
    write_docx(out / DOCX, fam, plan)
    (out / HTML).write_text(write_html(fam, plan), encoding="utf-8")
    md = mc.plan_md(fam, plan)
    (out / MD).write_text(md, encoding="utf-8")
    state = {**plan, "家庭": st["家庭"], "今天": st["今天"], "避开": st.get("避开") or [],
             "价格": st.get("价格") or {}, "格子": _cells(days)}
    (out / STATE).write_text(json.dumps(state, ensure_ascii=False, indent=1), encoding="utf-8")
    diff = after - before
    word = "多了" if diff > 0.5 else ("少了" if diff < -0.5 else "基本没变")
    if note:
        print(note)
    print(f"第 {i + 1} 天（{days[i].date}）{sit.meal}：{old.name} → {new.name}")
    print(f"买菜 {_money(before)} → {_money(after)} 元，{word}"
          + (f" {_money(abs(diff))} 元" if abs(diff) >= 0.5 else ""))
    sit_now = [s for s in days[i].sits if s.meal == sit.meal and any(d is new for d in s.dishes)]
    for s2 in sit_now[:1]:
        for mi in s2.eaters:
            g = s2.grams.get(new.name, {}).get(mi, 0)
            if g:
                print(f"  {fam.members[mi].name}：「{new.name}」{g:.0f} 克")
    if i + 1 < len(days):
        bx = [s for s in days[i + 1].sits if s.boxed]
        if bx and nxt_box and [d.name for d in bx[0].dishes] != [d.name for d in nxt_box[0].dishes]:
            print(f"  第 {i + 2} 天带饭：" + "、".join(d.name for d in bx[0].dishes))
    if _check_md(md):
        print("⚠ 菜谱说明里有要改的写法，见上面的行号")
        return 2
    print(f"已更新 {out}/：{FILES}")
    return 0


# ---------------------------------------------------------------- 查菜

def cmd_dishes(a) -> int:
    today = system_today()
    doc = read_json(a.json, "家庭.json")
    fam = mc.load_doc(doc, today, Path(a.json).name)
    pool = mc.Pool(fam, mc.make_filters(fam))
    q = (a.q or "").strip()
    role, meal = (a.role or "").strip(), (a.meal or "").strip()
    if role and not pool.has(role):
        print(f"菜库里没有「{role}」这个角色，可以用的是：{'、'.join(sorted(pool.by_role))}")
        return 1
    ok, no = [], []
    mine = mc.own_dishes(fam)[0]
    # 跟 Pool 一样：自己的菜跟菜库重名时只列自己的。
    own_names = {str(c.get("名") or "").strip() for c in fam.own if isinstance(c, dict)}
    for d in [d for d in mc.library().dishes if d.name not in own_names] + mine:
        if q and q not in d.name:
            continue
        if role and d.role != role:
            continue
        if meal and d.meals and meal not in d.meals:
            continue
        bad = mc.why(d, pool.f)
        if bad:
            no.append((d, bad))
        else:
            ok.append(d)
    print(f"家里这些条件能排的{role or '菜'}：{len(ok)} 道" + (f"，含「{q}」" if q else ""))
    for d in ok[: a.limit if hasattr(a, "limit") else 200]:
        print(f"  {d.name}（{d.role}，约 {d.minutes} 分钟，每 100 克 {d.nut['能量']:.0f} 千卡）")
    if len(ok) > 200:
        print(f"  ……还有 {len(ok) - 200} 道，用 --q 或 --role 缩小范围")
    if no:
        print(f"排不了的：{len(no)} 道（加 --all 看原因）")
        if getattr(a, "all", False):
            cnt = defaultdict(int)
            for _d, why in no:
                cnt[why] += 1
            for why, n in sorted(cnt.items(), key=lambda x: -x[1]):
                print(f"  {why}：{n} 道")
    return 0


def cmd_prices(a) -> int:
    path = Path(a.out)
    mc.prices_csv(path)
    n = sum(1 for x in mc.data().ing.values() if not x.pantry and x.price > 0)
    print(f"导出了 {n} 样食材的参考价到 {path}。")
    print("按当地行情改「单价」这一列（单位见「单位」列），改完用 plan --prices 传回来；不用改就删掉这个文件。")
    print("参考价只用来估买菜要花多少钱，不影响菜谱和份量。")
    return 0


def cmd_doctor(_a) -> int:
    import platform
    print(f"Python {platform.python_version()}（{platform.system()}）")
    ok = True
    for mod, why in (("openpyxl", "一周菜谱.xlsx"), ("docx", "菜谱.docx")):
        try:
            m = __import__(mod)
            print(f"  ✓ {mod} {getattr(m, '__version__', '')}（{why}）")
        except ImportError:
            ok = False
            print(f"  ✗ 缺 {mod}（{why}）：重新运行一次 <运行> 会自动安装 requirements.txt 里的包")
    try:
        lib = mc.library()
        kinds = Counter_role(lib)
        print(f"  ✓ 菜库 {len(lib.dishes)} 道：" + "、".join(f"{k} {v}" for k, v in sorted(kinds.items())))
        miss = [g for g in mc.GUIDE_ROWS if not any(d.col.get(g, 0) > 0 for d in lib.dishes)]
        if miss:
            ok = False
            print(f"  ✗ 菜库里没有能提供这些的菜：{'、'.join(miss)}")
        print(f"  ✓ 食材 {len(mc.data().ing)} 种，标准 {len(mc.data().targets)} 组")
    except Exception as e:  # noqa: BLE001
        ok = False
        print(f"  ✗ 菜库读不出来（{type(e).__name__}）：{e}")
    print("全部就绪" if ok else "有缺的，见上面的 ✗")
    return 0 if ok else 1


def Counter_role(lib) -> dict:
    out = defaultdict(int)
    for d in lib.dishes:
        out[d.role] += 1
    return out


# ---------------------------------------------------------------- 输出：xlsx

def write_xlsx(path: Path, fam, plan: dict, lib: dict) -> None:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    names = [m["称呼"] for m in plan["成员"]]
    bold = Font(bold=True)
    head_fill = PatternFill("solid", fgColor="E5E7EB")
    box_fill = PatternFill("solid", fgColor="FFF8E1")
    wb = Workbook()
    stamp = _pin_time(plan)
    wb.properties.created = stamp
    wb.properties.modified = stamp

    # 每日菜单
    ws = wb.active
    ws.title = "每日菜单"
    ws.append(["日期", "星期", "餐", "菜", "带饭"] + names + ["能量（千卡）", "分钟", "做法"])
    for d in plan["每日"]:
        rows = sorted(d["明细"], key=lambda r: (MEAL_ORDER.get(r["餐"], 9), r["菜"]))
        for r in rows:
            ws.append([d["日期"], d["周几"], r["餐"], r["菜"], "是" if r["带饭"] else ""]
                      + [r["每人克数"].get(n) or "" for n in names]
                      + [r["能量"], r["分钟"], r["法"]])
            if r["带饭"]:
                for c in ws[ws.max_row][:5]:
                    c.fill = box_fill
    _head(ws, bold, head_fill)
    ws.freeze_panes = "A2"
    for col, w in zip("ABCDEFGHIJKLMN", (12, 6, 9, 22) + (9,) * len(names) + (12, 8, 8)):
        ws.column_dimensions[col].width = w

    # 营养对照
    ws2 = wb.create_sheet("营养对照")
    ws2.append(["称呼", "项目", "一周合计", "一周目标", "情况"])
    for m in plan["成员"]:
        n = plan["天数"]
        ws2.append([m["称呼"], "能量（千卡）", m["能量"], m["能量目标"] * n, f"{_pct(m['一周平均'], m['能量目标'])}%"])
        ws2.append([m["称呼"], "蛋白质（克）", m["蛋白质"], round(m["蛋白质目标"] * n, 1),
                    f"{_pct(m['蛋白质'], m['蛋白质目标'] * n)}%"])
        for k in mc.GUIDE_ROWS:
            got, want = m["食物量"][k]
            ws2.append([m["称呼"], f"{k}（克）", got, want * n, f"{_pct(got, want * n)}%"])
        for k, (got, want) in m["微量"].items():
            ws2.append([m["称呼"], k, round(got, 1), round(want * n, 1), f"{_pct(got, want * n)}%"])
        for name, good, desc in m["周检查"]:
            ws2.append([m["称呼"], name, "✓" if good else "⚠", "", desc])
        ws2.append([])
    _head(ws2, bold, head_fill)
    ws2.freeze_panes = "A2"
    for col, w in zip("ABCDE", (10, 26, 12, 12, 30)):
        ws2.column_dimensions[col].width = w

    # 买菜清单
    ws3 = wb.create_sheet("买菜清单")
    ws3.append(["趟", "区", "名称", "买多少", "单位", "单价（元）", "金额（元）", "已买"])
    sh = plan["买菜"]
    for t in range(1, sh["趟数"] + 1):
        rows = [r for r in sh["项"] if r["趟"] == t]
        if not rows:
            continue
        ws3.append([f"第 {t} 趟"])
        ws3.cell(row=ws3.max_row, column=1).font = bold
        for r in sorted(rows, key=lambda r: (r["区"], r["名"])):
            weigh = r["单位"] in mc.WEIGH_UNITS
            ws3.append(["", r["区"], r["名"], r["克"] if weigh else round(r["克"] / (r["单位克"] or 1), 2),
                        "克" if weigh else r["单位"],
                        r["单价"], r["钱"], ""])
    ws3.append(["合计", "", f"{len(sh['项'])} 样", "", "", "", sh["总计"], ""])
    ws3.cell(row=ws3.max_row, column=1).font = bold
    ws3.cell(row=ws3.max_row, column=7).font = bold
    if mc.trace_text(sh):
        ws3.append([mc.trace_text(sh)])
    _head(ws3, bold, head_fill)
    ws3.freeze_panes = "A2"
    for col, w in zip("ABCDEFGH", (9, 10, 18, 10, 7, 12, 12, 8)):
        ws3.column_dimensions[col].width = w

    # 带饭
    ws4 = wb.create_sheet("带饭")
    ws4.append(["日期", "星期", "吃的人", "菜", "份量（克）"])
    for d in plan["每日"]:
        boxed = [r for r in d["明细"] if r["带饭"]]
        if not boxed:
            continue
        for r in sorted(boxed, key=lambda r: r["菜"]):
            ws4.append([d["日期"], d["周几"], "、".join(r["每人克数"]), r["菜"],
                        "、".join(f"{k} {v:g}" for k, v in r["每人克数"].items())])
    if ws4.max_row == 1:
        ws4.append(["这几天不用带饭"])
    _head(ws4, bold, head_fill)
    ws4.freeze_panes = "A2"
    for col, w in zip("ABCDE", (12, 6, 14, 22, 30)):
        ws4.column_dimensions[col].width = w

    # 菜的明细
    ws5 = wb.create_sheet("菜的明细")
    ws5.append(["日期", "餐", "菜", "用料（每 100 克菜的克数）", "做法", "分钟"])
    for d in plan["每日"]:
        seen = set()
        for r in sorted(d["明细"], key=lambda r: (MEAL_ORDER.get(r["餐"], 9), r["菜"])):
            if r["菜"] in seen:
                continue
            seen.add(r["菜"])
            dish = lib.get(r["菜"])
            items = "、".join(f"{n} {g:g}" for n, g in dish.items) if dish else ""
            ws5.append([d["日期"], r["餐"], r["菜"], items, r["法"], r["分钟"]])
    _head(ws5, bold, head_fill)
    ws5.freeze_panes = "A2"
    for col, w in zip("ABCDEF", (12, 9, 22, 46, 8, 8)):
        ws5.column_dimensions[col].width = w
    for row in ws5.iter_rows(min_row=2):
        row[3].alignment = Alignment(wrap_text=True, vertical="center")

    wb.save(path)
    _rezip(path, stamp)

def _head(ws, bold, fill) -> None:
    for c in ws[1]:
        c.font = bold
        c.fill = fill
    ws.freeze_panes = "A2"


# ---------------------------------------------------------------- 输出：docx

def _pin_time(plan: dict):
    """文档属性里的时间写成计划开始那天：不然同一个种子跑两次，xlsx 和 docx 的字节就不一样，
    用户改了一处再重跑，也没法用比对看出到底哪里变了。"""
    from datetime import datetime
    return datetime.fromisoformat(plan["开始"] + "T00:00:00")


def _rezip(path: Path, stamp) -> None:
    """openpyxl、python-docx 存盘时，压缩包里每个条目的时间取的是当下，和内容无关；
    openpyxl 还会把 docProps/core.xml 里的「修改时间」改成当下。
    照原顺序重打一遍，时间统一成当天，字节才稳定。"""
    import re
    import zipfile
    t = (max(1980, stamp.year), stamp.month, stamp.day, 0, 0, 0)
    fixed = stamp.strftime("%Y-%m-%dT%H:%M:%SZ").encode()
    stamp_xml = re.compile(rb"(<dcterms:modified[^>]*>)[^<]*(</dcterms:modified>)")
    with zipfile.ZipFile(path) as src:
        members = [(i.filename, src.read(i.filename)) for i in src.infolist()]
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as dst:
        for name, data in members:
            if name == "docProps/core.xml":
                data = stamp_xml.sub(lambda m: m.group(1) + fixed + m.group(2), data)
            info = zipfile.ZipInfo(name, date_time=t)
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o600 << 16
            dst.writestr(info, data)


def write_docx(path: Path, fam, plan: dict) -> None:
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Pt

    doc = Document()
    stamp = _pin_time(plan)
    doc.core_properties.created = stamp
    doc.core_properties.modified = stamp
    st = doc.styles["Normal"]
    st.font.name = "宋体"
    st.font.size = Pt(10.5)

    h = doc.add_heading(f"一周菜谱（{plan['开始']} 起 {plan['天数']} 天）", 0)
    h.alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_paragraph(_disclaimer())

    doc.add_heading("家里的人", 1)
    t = doc.add_table(rows=1, cols=4)
    t.style = "Table Grid"
    for i, x in enumerate(("称呼", "情况", "能量目标", "一周平均")):
        t.rows[0].cells[i].text = x
    for m in plan["成员"]:
        cells = t.add_row().cells
        cells[0].text = m["称呼"]
        cells[1].text = m["情况"]
        cells[2].text = f"{m['能量目标']} 千卡"
        cells[3].text = f"{m['一周平均']} 千卡"

    doc.add_heading("每天吃什么", 1)
    for d in plan["每日"]:
        doc.add_heading(f"{d['日期']}（{d['周几']}）", 2)
        menu = defaultdict(list)
        for r in sorted(d["明细"], key=lambda r: (MEAL_ORDER.get(r["餐"], 9), r["菜"])):
            if r["菜"] not in menu[r["餐"]]:
                menu[r["餐"]].append(r["菜"])
        for meal, ds in menu.items():
            pgh = doc.add_paragraph()
            pgh.add_run(f"{meal}：").bold = True
            pgh.add_run("、".join(ds))
        grams = defaultdict(list)
        for r in sorted(d["明细"], key=lambda r: (MEAL_ORDER.get(r["餐"], 9), r["菜"])):
            if r["带饭"]:
                grams[r["菜"]].append(r["每人克数"])
        if grams:
            pgh = doc.add_paragraph()
            pgh.add_run("带饭：").bold = True
            pgh.add_run("、".join(grams))

    doc.add_heading("吃得够不够", 1)
    doc.add_paragraph("写成「实际 / 目标」，差两成以上标 ↑ 或 ↓。")
    for m in plan["成员"]:
        doc.add_heading(f"{m['称呼']}（{m['情况']}）", 2)
        n = plan["天数"]
        doc.add_paragraph(f"能量：{m['能量']} / {m['能量目标'] * n} 千卡（{n} 天合计）")
        doc.add_paragraph(f"蛋白质：{m['蛋白质']} / {round(m['蛋白质目标'] * n, 1)} 克")
        t = doc.add_table(rows=1, cols=2)
        t.style = "Table Grid"
        for i, x in enumerate(("食物", f"一周合计 / 目标（克）")):
            t.rows[0].cells[i].text = x
        for k in mc.GUIDE_ROWS:
            got, want = m["食物量"][k]
            cells = t.add_row().cells
            cells[0].text = k
            cells[1].text = mc._fmt_pair(got, want * n)
        if m["周检查"]:
            doc.add_paragraph("")
            t = doc.add_table(rows=1, cols=2)
            t.style = "Table Grid"
            for i, x in enumerate(("一周该做到", "情况")):
                t.rows[0].cells[i].text = x
            for name, good, desc in m["周检查"]:
                cells = t.add_row().cells
                cells[0].text = name
                cells[1].text = ("✓ " if good else "⚠ ") + desc
        if m["微量"]:
            doc.add_paragraph("微量营养素（实际 / 推荐）：" + "、".join(
                f"{k} {mc._fmt_pair(v[0], v[1] * n)}" for k, v in m["微量"].items()))

    doc.add_heading("买菜", 1)
    sh = plan["买菜"]
    doc.add_paragraph(f"一共 {len(sh['项'])} 样，合计约 {_money(sh['总计'])} 元，分 {sh['趟数']} 趟。"
                      "价格是参考价，以当地实际为准。")
    for t in range(1, sh["趟数"] + 1):
        rows = [r for r in sh["项"] if r["趟"] == t]
        if not rows:
            continue
        doc.add_heading(f"第 {t} 趟", 2)
        for zone in sorted({r["区"] for r in rows}):
            zs = [r for r in rows if r["区"] == zone]
            doc.add_paragraph(f"{zone}：" + "、".join(mc.buy_text(r) for r in zs))
    if sh["常备"]:
        doc.add_paragraph(mc.pantry_text(sh))
    if sh.get("已有"):
        doc.add_paragraph("家里已有、没算进去的（这周大约要用这么多，看看够不够）："
                          + "、".join(f"{r['名']} {r['克']:g} 克" for r in sh["已有"]))
    if mc.trace_text(sh):
        doc.add_paragraph(mc.trace_text(sh))
    if plan["提醒"]:
        doc.add_heading("要留意的", 1)
        for x in plan["提醒"]:
            doc.add_paragraph(x, style="List Bullet")
    doc.save(path)
    _rezip(path, stamp)

# ---------------------------------------------------------------- 输出：html

_CSS = """
body{font-family:-apple-system,"PingFang SC","Microsoft YaHei",sans-serif;margin:0;padding:16px 16px 60px;
     background:#f7f8f7;color:#1f2328;line-height:1.6}
h1{font-size:20px;margin:0 0 4px}
.sub{color:#5b636b;font-size:13px;margin-bottom:14px}
h2{font-size:16px;margin:22px 0 8px}
.zone{font-size:13px;color:#5b636b;margin:12px 0 4px}
table{width:100%;border-collapse:collapse;background:#fff;border-radius:8px;overflow:hidden;
      box-shadow:0 1px 2px rgba(0,0,0,.06)}
td{padding:9px 10px;border-bottom:1px solid #eef0ee;font-size:14px;vertical-align:middle}
tr:last-child td{border-bottom:0}
td.num{text-align:right;color:#5b636b;font-size:13px;white-space:nowrap}
label{display:flex;align-items:center;gap:9px;cursor:pointer}
input[type=checkbox]{width:18px;height:18px;accent-color:#2f8f5b;flex:none}
input:checked+span{color:#9aa3ab;text-decoration:line-through}
.total{font-weight:600;border-top:2px solid #eef0ee}
.note{background:#fff;border-radius:8px;padding:12px 14px;font-size:13px;color:#4a5560;
      box-shadow:0 1px 2px rgba(0,0,0,.06)}
.note li{margin:4px 0}
.pantry{color:#5b636b;font-size:13px}
@media (max-width:480px){td{padding:8px 6px;font-size:13px}}
"""

_JS = """
(function(){
  var KEY='meal-shop-v1';
  var saved={};
  try{saved=JSON.parse(localStorage.getItem(KEY)||'{}')}catch(e){saved={}}
  var boxes=document.querySelectorAll('input[type=checkbox]');
  var total=0;
  function rest(){
    var n=0;
    for(var i=0;i<boxes.length;i++){if(!boxes[i].checked){n++}}
    document.getElementById('rest').textContent=n;
  }
  for(var i=0;i<boxes.length;i++){
    var b=boxes[i];
    if(saved[b.dataset.k]){b.checked=true}
    b.addEventListener('change',function(){
      saved[this.dataset.k]=this.checked;
      try{localStorage.setItem(KEY,JSON.stringify(saved))}catch(e){}
      rest();
    });
  }
  document.getElementById('clear').addEventListener('click',function(){
    saved={};
    try{localStorage.removeItem(KEY)}catch(e){}
    for(var i=0;i<boxes.length;i++){boxes[i].checked=false}
    rest();
  });
  rest();
})();
"""


def write_html(fam, plan: dict) -> str:
    sh = plan["买菜"]
    days = plan["每日"]
    span = days[0]["日期"] if len(days) == 1 else f"{days[0]['日期']} 到 {days[-1]['日期']}"
    L = ["<!doctype html>", '<html lang="zh-CN"><head><meta charset="utf-8">',
         '<meta name="viewport" content="width=device-width,initial-scale=1">',
         f"<title>买菜清单（{span}）</title>", f"<style>{_CSS}</style></head><body>",
         f"<h1>买菜清单</h1>",
         f'<div class="sub">{span}，{len(sh["项"])} 样，合计约 {_money(sh["总计"])} 元，'
         f'分 {sh["趟数"]} 趟。还有 <b id="rest">0</b> 样没买。勾选会自动存在这台设备上，关掉网页再打开还在。</div>']
    for t in range(1, sh["趟数"] + 1):
        rows = [r for r in sh["项"] if r["趟"] == t]
        if not rows:
            continue
        L.append(f"<h2>第 {t} 趟</h2>")
        for zone in sorted({r["区"] for r in rows}):
            zs = [r for r in rows if r["区"] == zone]
            L.append(f'<div class="zone">{zone}</div><table>')
            for r in sorted(zs, key=lambda r: r["名"]):
                L.append(f'<tr><td><label><input type="checkbox" data-k="{_esc(r["名"])}">'
                         f'<span>{_esc(mc.buy_text(r))}</span></label></td>'
                         f'<td class="num">{_money(r["钱"])} 元</td></tr>')
            L.append("</table>")
    L.append(f'<h2>合计</h2><table><tr class="total"><td>一共</td>'
             f'<td class="num">{_money(sh["总计"])} 元</td></tr></table>')
    if sh["常备"]:
        L.append('<h2>出门前看看家里还有没有</h2><div class="pantry">' + _esc(mc.pantry_text(sh)) + "</div>")
    if mc.trace_text(sh):
        L.append(f'<div class="pantry" style="margin-top:8px">{_esc(mc.trace_text(sh))}</div>')
    if plan["提醒"]:
        L.append('<h2>要留意的</h2><div class="note"><ul>')
        for x in plan["提醒"]:
            L.append(f"<li>{_esc(x)}</li>")
        L.append("</ul></div>")
    L.append(f'<div class="note" style="margin-top:14px">{_esc(_disclaimer())}</div>')
    L.append('<p><button id="clear" style="margin-top:14px;padding:8px 14px;border:1px solid #d5dad6;'
             'background:#fff;border-radius:8px;font-size:14px">全部取消勾选</button></p>')
    L.append(f"<script>{_JS}</script></body></html>")
    return "\n".join(L)


def _esc(s) -> str:
    return (str(s).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
            .replace('"', "&quot;"))


# ---------------------------------------------------------------- 入口

def main(argv=None) -> int:
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except (AttributeError, ValueError):
            pass
    ap = argparse.ArgumentParser(description="家庭菜谱与买菜清单",
                                 formatter_class=argparse.RawDescriptionHelpFormatter, epilog=__doc__)
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("plan", help="排一周菜")
    p.add_argument("--json", required=True, help="家庭.json")
    p.add_argument("--out", default="菜谱")
    p.add_argument("--days", default=7, help="排几天（1～7），默认 7")
    p.add_argument("--start", help="从哪天开始，默认今天")
    p.add_argument("--seed", default=1, help="换一个数字就换一套菜，同一个数字每次一样")
    p.add_argument("--prices", help="改过的价格.csv（prices 子命令导出的）")
    p.add_argument("--avoid", help="这次不要的菜，逗号分隔")
    p = sub.add_parser("swap", help="换掉某道菜")
    p.add_argument("--state", default=str(Path("菜谱") / STATE), help="计划.json")
    p.add_argument("--day", required=True, help="第几天（从 1 数）")
    p.add_argument("--meal", required=True, help="早餐、午餐、晚餐或某个加餐")
    p.add_argument("--dish", required=True, help="要换掉的菜名")
    g = p.add_mutually_exclusive_group()
    g.add_argument("--to", help="换成这道菜")
    g.add_argument("--auto", action="store_true", help="脚本自己挑一道更合适的")
    p = sub.add_parser("dishes", help="看能排哪些菜")
    p.add_argument("--json", required=True)
    p.add_argument("--q", help="按菜名里的字筛")
    p.add_argument("--role", help="主食、荤、半荤、素、汤、蛋、奶、水果、坚果、饮品")
    p.add_argument("--meal", help="哪一餐能排")
    p.add_argument("--all", action="store_true", help="把排不了的原因都列出来")
    p = sub.add_parser("prices", help="导出参考价")
    p.add_argument("--out", default="价格.csv")
    sub.add_parser("doctor")
    a = ap.parse_args(argv)
    try:
        return {"plan": cmd_plan, "swap": cmd_swap, "dishes": cmd_dishes,
                "prices": cmd_prices, "doctor": cmd_doctor}[a.cmd](a)
    except mc.UserError as e:
        print(f"✗ {e}")
        return 1
    except UserError as e:
        print(f"✗ {e}")
        return 1


if __name__ == "__main__":
    sys.exit(main())
