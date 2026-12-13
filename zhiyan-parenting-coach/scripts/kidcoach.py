"""科学育儿：本机算月龄、对照国家的预警征象表、记睡眠吃奶辅食情绪、出就诊要问的问题。不联网、不调用模型，不判断正常不正常。"""
from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import sys
from collections import Counter, defaultdict
from pathlib import Path

import hk_route as hk

SRC = "国家基本公共卫生服务规范（第三版）「0～6 岁儿童健康管理服务规范」里的「儿童生长发育监测图·预警征象」"
# 月龄: (说法, [预警征象])，照原表抄，不增不减
WARN = {
    3: ("3 月", ["对很大声音没有反应", "逗引时不发音或不会微笑", "不注视人脸，不追视移动人或物品", "俯卧时不会抬头"]),
    6: ("6 月", ["发音少，不会笑出声", "不会伸手抓物", "紧握拳松不开", "不能扶坐"]),
    8: ("8 月", ["听到声音无应答", "不会区分生人和熟人", "双手间不会传递玩具", "不会独坐"]),
    12: ("12 月", ["呼唤名字无反应", "不会模仿“再见”或“欢迎”动作", "不会用拇食指对捏小物品", "不会扶物站立"]),
    18: ("18 月", ["不会有意识叫“爸爸”或“妈妈”", "不会按要求指人或物", "与人无目光交流", "不会独走"]),
    24: ("24 月", ["不会说 3 个物品的名称", "不会按吩咐做简单事情", "不会用勺吃饭", "不会扶栏上楼梯/台阶"]),
    30: ("30 月", ["不会说 2-3 个字的短语", "兴趣单一、刻板", "不会示意大小便", "不会跑"]),
    36: ("3 岁", ["不会说自己的名字", "不会玩“拿棍当马骑”等假想游戏", "不会模仿画圆", "不会双脚跳"]),
    48: ("4 岁", ["不会说带形容词的句子", "不能按要求等待或轮流", "不会独立穿衣", "不会单脚站立"]),
    60: ("5 岁", ["不能简单叙说事情经过", "不知道自己的性别", "不会用筷子吃饭", "不会单脚跳"]),
    72: ("6 岁", ["不会表达自己的感受或想法", "不会玩角色扮演的集体游戏", "不会画方形", "不会奔跑"]),
}
LOG = {"睡": "睡眠", "奶": "吃奶", "辅食": "辅食", "情绪": "情绪", "大便": "大便"}
BAD = re.compile(r"\d+\s*(?:mg|毫克|ml/kg|mL/kg)|布洛芬|美林|对乙酰氨基酚|泰诺林|头孢|阿莫西林|蒙脱石|发育(?:正常|落后|迟缓)|是自闭|是多动|偏矮|偏瘦|偏胖|比同龄|别人家")


def day(s):
    try:
        return dt.date.fromisoformat(s)
    except ValueError:
        raise hk.UserError(f"日期写成 2026-01-31 这样：{s}")


def months(b, d):
    if d < b:
        raise hk.UserError("日期在出生之前")
    return (d.year - b.year) * 12 + d.month - b.month - (d.day < b.day)


def early_days(s):
    """孕周（34 或 34+2）→ 比 40 周早了几天；不到 3 周的不算早产，返回 0"""
    m = re.fullmatch(r"(\d{2})(?:\+([0-6]))?", s.strip())
    if not m or not 22 <= int(m[1]) <= 43:
        raise hk.UserError(f"孕周写成 34 或 34+2 这样：{s}")
    n = 280 - int(m[1]) * 7 - int(m[2] or 0)
    return n if n > 21 else 0


def cmd_age(a):
    b, d = day(a.birth), day(a.on) if a.on else dt.date.today()
    m = months(b, d)
    if m >= 84:
        raise hk.UserError("本技能只管 0～6 岁")
    print(f"{d} 是 {m // 12} 岁 {m % 12} 个月（{m} 月龄，出生第 {(d - b).days} 天）")
    if a.weeks:
        early = early_days(a.weeks)
        if early and m < 24:
            cb = b + dt.timedelta(days=early)
            print(f"早产 {early // 7} 周 {early % 7} 天，矫正月龄 {months(cb, d) if d >= cb else 0} 个月（矫正到 2 岁，以儿保医生的算法为准）")


def cmd_warn(a):
    if a.month is None and not a.birth:
        raise hk.UserError("给出生日期（2026-01-31），或者 --month 月龄")
    m = a.month if a.month is not None else months(day(a.birth), day(a.on) if a.on else dt.date.today())
    if m >= 84:
        raise hk.UserError("本技能只管 0～6 岁")
    ms = [(m, "实际月龄" if a.weeks else "")]
    if a.weeks:
        if a.month is not None:
            raise hk.UserError("早产的给出生日期，不要只给 --month")
        early = early_days(a.weeks)
        if early and m < 24:
            cb, d = day(a.birth) + dt.timedelta(days=early), day(a.on) if a.on else dt.date.today()
            ms.append((months(cb, d) if d >= cb else 0, "矫正月龄"))
    for i, (x, name) in enumerate(ms):
        show(x, name, last=i == len(ms) - 1)
    if len(ms) > 1:
        print("\n原表没写早产儿按哪个月龄，两行都列出来，以儿保医生的算法为准。")


def show(m, name, last=True):
    ks = [k for k in WARN if k <= m]
    head = f"{name} {m} 个月" if name else f"{m} 月龄"
    if not ks:
        print(f"{head}，还没到第一个时间点（3 月）。照儿保的时间去体检。\n")
        return
    k = ks[-1]
    print(f"{head}，对照「{WARN[k][0]}」这一行：\n")
    for i, w in enumerate(WARN[k][1], 1):
        print(f"{i}. {w}")
    if not last:
        print()
        return
    nx = [x for x in WARN if x > m]
    print(f"\n来源：{SRC}。原表写明：该年龄段任何一条预警征象阳性，提示有发育偏异的可能。")
    print("有任何一条，带着这张单子去儿保科或发育行为科请医生看；一条都没有也不等于没问题，照时间去儿保。")
    if nx:
        print(f"下一个时间点：{WARN[nx[0]][0]}")


def cmd_log(a):
    f = Path(a.log).expanduser()
    rows = json.loads(f.read_text(encoding="utf-8")) if f.exists() else []
    k = LOG.get(a.kind, a.kind)
    if k not in LOG.values():
        raise hk.UserError("类别填：" + "、".join(LOG))
    d = day(a.on) if a.on else dt.date.today()
    rows.append({"date": d.isoformat(), "kind": k, "note": a.note, "hours": a.hours})
    f.write_text(json.dumps(rows, ensure_ascii=False, indent=1), encoding="utf-8")
    print(f"记下了：{d} {k} {a.note}（共 {len(rows)} 条，{f}）")


def cmd_week(a):
    f = hk.need_file(a.log, ".json")
    rows = json.loads(f.read_text(encoding="utf-8"))
    end = day(a.on) if a.on else dt.date.today()
    lo = end - dt.timedelta(days=6)
    rows = [r for r in rows if lo.isoformat() <= r["date"] <= end.isoformat()]
    if not rows:
        print(f"{lo} 到 {end} 没有记录")
        return 0
    print(f"# {lo} 到 {end}\n")
    g = defaultdict(list)
    for r in sorted(rows, key=lambda r: r["date"]):
        g[r["kind"]].append(r)
    for k, xs in g.items():
        print(f"## {k}（{len(xs)} 条）")
        hs = defaultdict(float)
        for r in xs:
            if r.get("hours"):
                hs[r["date"]] += r["hours"]
        if hs:
            print("- 每天合计：" + "、".join(f"{d[5:]} {h:g} 小时" for d, h in hs.items()))
        for r in xs:
            print(f"- {r['date'][5:]} {r['note']}" + (f"（{r['hours']:g} 小时）" if r.get("hours") else ""))
        print()
    print("只汇总记录，不评价多少。担心的带给儿保医生看。")


def cmd_ask(a):
    m = months(day(a.birth), day(a.on) if a.on else dt.date.today())
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path("要问医生的.md"))
    out.write_text(f"""# 要问医生的（{m} 月龄）

- 出生：{a.birth}　去的科室：【儿保科 / 发育行为科 / 儿科】
- 最担心的一件事：{a.worry}
- 从什么时候开始、多久一次：【家长填】
- 孩子现在会什么（说几个词、听不听得懂、叫名字回不回头、走跑跳）：【家长填】
- 睡觉、吃饭、大小便：【家长填】
- 在吃的药、以前查过什么：【家长填】

## 问题

1. 这个情况要不要做检查？做哪些？
2. 回家要观察什么？出现什么要马上来？
3. 在家可以怎么陪他练？
4. 下次什么时候来？
""", encoding="utf-8")
    print(f"已写：{out}")


def cmd_check(a):
    t = hk.read_text(hk.need_file(a.file, ".md", ".txt", ".docx"))
    hit = list(dict.fromkeys(m[0] for m in BAD.finditer(t)))
    print("要改：" + "、".join(hit) + "（不写药名剂量、不下判断、不和别的孩子比）" if hit else "没有药名剂量、判断和比较的话。")
    return 1 if hit else 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="kidcoach.py")
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    c = s.add_parser("age", help="月龄"); c.add_argument("birth"); c.add_argument("--on"); c.add_argument("--weeks", help="出生孕周，如 34+2")
    c = s.add_parser("warn", help="对照预警征象"); c.add_argument("birth", nargs="?"); c.add_argument("--month", type=int); c.add_argument("--on"); c.add_argument("--weeks", help="早产的给出生孕周，如 34+2")
    c = s.add_parser("log", help="记一条"); c.add_argument("log"); c.add_argument("kind"); c.add_argument("note"); c.add_argument("--hours", type=float); c.add_argument("--on")
    c = s.add_parser("week", help="一周汇总"); c.add_argument("log"); c.add_argument("--on")
    c = s.add_parser("ask", help="要问医生的"); c.add_argument("birth"); c.add_argument("worry"); c.add_argument("--on"); c.add_argument("--out")
    c = s.add_parser("check", help="查写给家长的文字"); c.add_argument("file")
    return hk.run(p, {"age": cmd_age, "warn": cmd_warn, "log": cmd_log, "week": cmd_week, "ask": cmd_ask, "check": cmd_check}, argv)


if __name__ == "__main__":
    sys.exit(main())
