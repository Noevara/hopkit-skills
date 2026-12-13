#!/usr/bin/env python3
"""zhiyan-story-mine：旧文挖掘。从自己的旧文里挑出能讲成故事的真实经历，建情节库，排小连载。

子命令：
  doctor                          检查档案、密钥、价格和情节库
  import [文件或文件夹...] [--kind 朋友圈] [--min 300]
                                  读旧文（公众号另存的网页、md、txt、docx），拆篇、去重，存副本（本机，¥0）
                                  不写路径就读 IP档案/旧文
  grade [--confirm] [--limit N] [--again] [--ids S0001 ...] [--model]
                                  模型给每篇定级 A/B/C、摘冲突和转折，程序逐字核对（先报价，--confirm 才扣费）
  build                           出 情节库.xlsx 和 情节库.html（本机，¥0；保留本人改的定级和备注）
  list [--grade AB] [--theme] [--view V1] [--brief]
                                  把情节库打印出来给 Codex 看
  show S0012 [...]                打印某几篇的定级和原文
  series [--example] [--file]     检查 连载/提纲.json（4–6 篇、每篇一个转折、情节编号存在且不重复）
  pick N [--platform]             给连载第 N 篇建内容包，接着用 zhiyan-style-writer 写
"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import sm_build  # noqa: E402
import sm_common as cm  # noqa: E402
import sm_grade  # noqa: E402
import sm_import  # noqa: E402
import sm_series  # noqa: E402
import zy_media as zm  # noqa: E402
import zy_spend as sp  # noqa: E402


def workspace(a) -> Path:
    ws = zm.find_workspace(a.workspace)
    if not zm.profile_dir(ws).is_dir():
        raise zm.UserError(f"{ws} 里没有 IP档案：先用 zhiyan-ip-profile 建档，或者 --workspace 写档案所在的文件夹")
    return ws


def cmd_doctor(a) -> int:
    import platform
    print(f"Python {platform.python_version()}（{platform.system()}）")
    try:
        cm.openpyxl()
        print("  ✓ openpyxl")
    except zm.UserError as e:
        print(f"  ✗ {e}")
    try:
        ws = workspace(a)
    except zm.UserError as e:
        print(f"  ✗ {e}")
        print("结论：先建 IP 档案（定级要按档案里的核心观点和内容方向归类）。")
        return 2
    zm.remember_workspace(ws)
    print(f"  ✓ IP 档案：{zm.profile_dir(ws)}")
    views = cm.core_views(ws)
    if views:
        print(f"  ✓ 核心观点 {len(views)} 条（情节按它们归类，连载围着其中一条排）")
    else:
        print("  ⚠ 档案里还没写「核心观点」：先补 3–5 条，不然没法按观点归类、排连载")
    dirs = cm.directions(ws)
    print(f"  · 主题按「内容方向」分：{'、'.join(dirs) if dirs else '档案没写，模型自己概括'}")
    old = zm.profile_dir(ws) / "旧文"
    n_old = len(list(old.glob("*.md"))) if old.is_dir() else 0
    print(f"  · IP档案/旧文 里有 {n_old} 篇（import 不写路径时读这里）")
    items = cm.corpus(ws)
    gs = cm.grades(ws)
    if items:
        by = {g: sum(1 for r in gs.values() if r["grade"] == g) for g in cm.GRADES_OK}
        print(f"  ✓ 情节库：{cm.mine_dir(ws)}（{len(items)} 篇，定级 {len(gs)} 篇：A {by['A']}、B {by['B']}、C {by['C']}）")
    else:
        print("  · 情节库：还没有，先 import 旧文")
    key = sp.resolve_key()
    if not key:
        print("  ✗ 没有找到密钥：定级（grade）要用。Codex 没接上本站时，设置环境变量 ZHIYAN_API_KEY")
        print("结论：import、build、series、pick 能用；grade 要先配好密钥。")
        return 1
    print(f"  ✓ 密钥（取自{sp.KEY_FROM}）")
    info = sp.account(sp.BASE_URL, key)
    if info:
        where = "这个密钥剩余额度" if info["scope"] == "key" else "账户余额"
        print(f"  ✓ {where}约 {sp.money(info['balance'])}")
    else:
        print("  ⚠ 查不到余额（网络不通或密钥不对）")
    try:
        p_in, p_out, how = sm_grade.prices(sm_grade.MODEL)
        per = sm_grade.est_tokens(1000) * p_in + sm_grade.OUT_TOKENS[0] * p_out
        print(f"  ✓ 定级模型 {sm_grade.MODEL}（{how}）：一篇 1000 字的旧文约 ¥{per:.3f}，100 篇约 ¥{per * 100:.1f}")
    except zm.UserError as e:
        print(f"  ⚠ {e}")
    print("import、build、list、series、pick 只在本机读写，不联网、不花钱；只有 grade 调用模型，先报价。")
    print("结论：可以用。")
    return 0


def cmd_import(a) -> int:
    return sm_import.run(workspace(a), a.paths, a.kind, a.min)


def cmd_grade(a) -> int:
    return sm_grade.run(workspace(a), a)


def cmd_build(a) -> int:
    return sm_build.run(workspace(a))


def cmd_list(a) -> int:
    ws = workspace(a)
    data, _ = sm_build.rows(ws)
    if not data:
        raise zm.UserError("还没有定级的旧文：先 import，再 grade")
    want = set((a.grade or "AB").upper().replace(",", "").replace("、", ""))
    shown = [r for r in data if r["_eff"] in want and (not a.theme or a.theme in r["主题"])
             and (not a.view or r["观点"] == a.view.upper())]
    views = cm.core_views(ws)
    if views and not a.brief:
        print("核心观点：" + "；".join(f"V{i} {v}" for i, v in enumerate(views, 1)))
    for r in shown:
        tags = "｜".join(x for x in (r["日期"], r["主题"], r["观点"], r["慎用"] and f"慎用：{r['慎用']}") if x)
        print(f"{r['编号']}【{r['_eff']}】{r['标题']}（{tags}）")
        if a.brief:
            continue
        for k in ("这件事", "冲突", "转折", "要补的细节", "提醒", "本人备注"):
            if r[k]:
                print(f"    {k}：{r[k]}")
        if r["_ts"]:
            print(f"    转折原句：「{r['_ts']}」")
    print(f"共 {len(shown)} 篇（等级 {'、'.join(sorted(want))}；全库定级 {len(data)} 篇）")
    return 0


def cmd_show(a) -> int:
    ws = workspace(a)
    items = {it["id"]: it for it in cm.corpus(ws)}
    gs = cm.grades(ws)
    mk = cm.marks(ws)
    for x in a.ids:
        x = x.strip().upper()
        it = items.get(x)
        if not it:
            print(f"✗ 情节库里没有 {x}")
            continue
        r = gs.get(x) or {}
        g = cm.effective(r, mk) if r else "未定级"
        print(f"===== {x}【{g}】{it['title']}（{it.get('date') or '日期不详'}，{it['chars']} 字）")
        if g == cm.DROP:
            print("本人在情节库里标了「不用」：不要用进连载、选题和稿子")
        note = (mk.get(x) or {}).get("备注")
        if note:
            print(f"本人备注：{note}")
        for k, lab in (("event", "这件事"), ("conflict", "冲突"), ("conflict_src", "冲突原句"), ("turn", "转折"),
                       ("turn_src", "转折原句"), ("missing", "要补"), ("verify", "要核实")):
            if r.get(k):
                print(f"{lab}：{r[k]}")
        if r.get("flags"):
            print(f"提醒：{'；'.join(r['flags'])}")
        print("----- 原文")
        print(cm.text_of(ws, it))
    return 0


def cmd_series(a) -> int:
    return sm_series.run_check(workspace(a), a.file, a.example)


def cmd_pick(a) -> int:
    return sm_series.run_pick(workspace(a), a.n, a.platform, a.again, a.file)


def main(argv=None) -> int:
    cm.setup_stdout()
    ap = argparse.ArgumentParser(prog="story_mine", description="旧文挖掘")
    ap.add_argument("--workspace", help="放 IP档案 的文件夹（第一次用、档案不在默认位置时写）")
    sub = ap.add_subparsers(dest="cmd", required=True)
    sub.add_parser("doctor")
    p = sub.add_parser("import")
    p.add_argument("paths", nargs="*", help="旧文的文件或文件夹；不写就读 IP档案/旧文")
    p.add_argument("--kind", default="", help="这批是什么：公众号、朋友圈、工作总结、口述……（记在原文副本里）")
    p.add_argument("--min", type=int, default=300, help="少于多少字的不要（默认 300；朋友圈、短动态可以写 80）")
    p = sub.add_parser("grade")
    p.add_argument("--confirm", action="store_true", help="本人同意报价后加上")
    p.add_argument("--limit", type=int, help="这次只定前 N 篇（先试一小批）")
    p.add_argument("--again", action="store_true", help="已经定过级的也重新定")
    p.add_argument("--ids", nargs="+", help="只定这几篇，如 S0012 S0030")
    p.add_argument("--model", help=f"换模型（默认 {sm_grade.MODEL}）")
    sub.add_parser("build")
    p = sub.add_parser("list")
    p.add_argument("--grade", help="等级，默认 AB；写 ABC 看全部")
    p.add_argument("--theme", help="只看某个主题")
    p.add_argument("--view", help="只看某条核心观点，如 V1")
    p.add_argument("--brief", action="store_true", help="只列标题")
    p = sub.add_parser("show")
    p.add_argument("ids", nargs="+")
    p = sub.add_parser("series")
    p.add_argument("--example", action="store_true", help="打印提纲的格式样例")
    p.add_argument("--file", help="提纲文件（默认 情节库/连载/提纲.json）")
    p = sub.add_parser("pick")
    p.add_argument("n", type=int, help="连载第几篇")
    p.add_argument("--platform", help="发在哪：公众号（默认）、小红书、知乎、口播")
    p.add_argument("--again", action="store_true", help="已经建过包的再建一个")
    p.add_argument("--file", help="提纲文件（默认 情节库/连载/提纲.json）")
    for s in sub.choices.values():
        s.add_argument("--workspace", default=argparse.SUPPRESS)
    a = ap.parse_args(argv)
    a.workspace = getattr(a, "workspace", None)
    cmds = {"doctor": cmd_doctor, "import": cmd_import, "grade": cmd_grade, "build": cmd_build, "list": cmd_list,
            "show": cmd_show, "series": cmd_series, "pick": cmd_pick}
    try:
        return cmds[a.cmd](a)
    except zm.UserError as e:
        print(f"✗ {e}")
        return 2


if __name__ == "__main__":
    sys.exit(main())
