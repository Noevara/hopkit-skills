"""商业计划书·财务测算：填一份假设，算出 3 年的收入、支出、利润、现金流，写成带公式的 Excel（改假设自动重算），
给出盈亏平衡月、最低现金、要融多少钱，乐观 / 基准 / 保守三种情景；核对计划书正文里的数字和测算对不对得上；给出计划书提纲。
不联网、不要 Key、免费。"""
from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path

import hk_route as hk
import bp_model as BM

OUTLINE = [
    ("一、项目概述（执行摘要）", "一页说清：做什么、给谁、为什么是现在、做到了什么、要多少钱、钱用在哪。最后写，放最前。"),
    ("二、痛点与需求", "谁在什么场景下遇到什么麻烦；现在怎么解决、哪里不好；用调研、访谈、数据说话。"),
    ("三、产品与服务", "产品是什么、怎么用、核心功能；和现有做法比好在哪；做到哪一步了（原型、上线、用户数）。"),
    ("四、市场分析", "目标客户画像；市场规模（自下而上算：客户数 × 客单价 × 购买频次）；增长趋势。数字写清来源。"),
    ("五、竞争分析", "直接、间接竞品对比表（价格、功能、目标客户、优缺点）；我们的差异和壁垒。"),
    ("六、商业模式", "怎么收钱：定价、收费方式、客单价、复购；一单生意的账（单价、直接支出、贡献额）。"),
    ("七、营销与推广", "获客方式、获客花费、转化率；第一批客户从哪来；推广节奏。"),
    ("八、运营计划与里程碑", "接下来 3 年按季度或半年列里程碑：产品、用户、收入、团队。"),
    ("九、团队", "创始人和核心成员：相关经历、分工、持股；顾问；还缺哪些人、怎么招。"),
    ("十、财务预测", "3 年收入、支出、利润、现金流（用测算表）；关键假设；盈亏平衡时间；三种情景。"),
    ("十一、融资计划", "要融多少、出让多少股份、钱怎么用（研发、市场、人员各占多少）、能撑多少个月、下一个里程碑。"),
    ("十二、风险与对策", "市场、竞争、技术、政策、团队风险，各写一条应对办法。"),
    ("附录", "调研数据、专利、合同、获奖、媒体报道、详细财务表。"),
]
KINDS = {"创业大赛": "比赛（互联网+、挑战杯、创青春）：评委看创新性、团队、商业可行性和社会价值，加「社会效益」「创新点」两节，财务别写得太乐观。",
         "融资": "给投资人：重点在市场空间、增长数据、团队、融资用途和估值逻辑，篇幅 15～25 页 PPT 或 20 页以内的文档。",
         "贷款": "给银行或申请补贴：重点在还款能力（现金流、抵押担保）、经营稳定性，财务要保守、能对得上流水。"}


def cmd_init(a):
    out = hk.new_path(Path(a.out or "财务假设.json").expanduser())
    t = dict(BM.TEMPLATE)
    if a.company:
        t["公司"] = a.company
    out.write_text(json.dumps(t, ensure_ascii=False, indent=1), encoding="utf-8")
    print(f"已出假设模板：{out}")
    print("按用户的情况改里面的数（单价、销量、增长、人员、房租、融资…），再用 model 命令算。")
    return 0


def scenarios(A, spec):
    out = []
    for s in spec:
        m = re.fullmatch(r"\s*([^=]+?)\s*=\s*([\d.]+)\s*[x×*]\s*([\d.]+)\s*", s)
        if not m:
            raise hk.UserError(f"--scenario 写成「乐观=1.3x1.1」（销量倍数 x 单价倍数）：{s}")
        out.append((m[1], float(m[2]), float(m[3])))
    return out or [("乐观", 1.3, 1.0), ("基准", 1.0, 1.0), ("保守", 0.6, 1.0)]


def summary(A, Y, mt):
    W = BM.wan
    be = f"第 {mt['盈亏平衡月']} 个月（{BM.month_label(A, mt['盈亏平衡月'])}）起每月经营利润为正" if mt["盈亏平衡月"] \
        else "36 个月内经营利润没有稳定转正"
    g = mt["收入年增长"]
    s = [("三年营业收入", "、".join(W(x) for x in Y["营业收入"])),
         ("收入年增长", "第 2 年 " + (f"{g[0]:.0%}" if g[0] is not None else "—") + "，第 3 年 " + (f"{g[1]:.0%}" if g[1] is not None else "—")),
         ("三年净利润", "、".join(W(x) for x in Y["净利润"])),
         ("第 3 年净利率", f"{mt['第3年净利率']:.1%}" if mt["第3年净利率"] is not None else "—"),
         ("盈亏平衡", be),
         ("最低现金", f"{W(mt['最低现金'])}（第 {mt['最低现金月']} 个月）"),
         ("前 6 个月平均每月净流出", W(mt["前6个月平均每月净流出"])),
         ("不融资时三年内最多缺", W(mt["不融资时还缺"]) if mt["不融资时还缺"] else "不缺（初始资金够用）"),
         ("三年年末现金", "、".join(W(x) for x in Y["年末现金"]))]
    if mt["现金变负月"]:
        s.append(("注意", f"第 {mt['现金变负月']} 个月（{BM.month_label(A, mt['现金变负月'])}）现金变成负数：融资要提前、加大，或者压缩支出"))
    return s


def cmd_model(a):
    A = BM.load(a.file)
    M, Y = BM.compute(A)
    mt = BM.metrics(A, M, Y)
    sc = []
    for name, v, p in scenarios(A, a.scenario):
        Ms, Ys = BM.compute(A, v, p)
        sc.append({"名称": name, "销量": v, "单价": p, "Y": Ys, "m": BM.metrics(A, Ms, Ys)})
    sm = summary(A, Y, mt)
    import bp_xlsx
    f = Path(a.file).expanduser()
    out = hk.new_path(Path(a.out).expanduser() if a.out else f.with_name(f"{A.get('公司') or f.stem}-财务测算.xlsx"))
    A2 = dict(A)
    A2["销量倍数"], A2["单价倍数"] = 1.0, 1.0
    bp_xlsx.write(out, A2, Y, sc, sm)
    js = out.with_suffix(".json")
    js.write_text(json.dumps({"起始年": A["_y"], "年度": {k: [round(x, 2) for x in v] for k, v in Y.items()},
                              "指标": {k: (v if not isinstance(v, float) else round(v, 2)) for k, v in mt.items()
                                     if not isinstance(v, list)}}, ensure_ascii=False, indent=1), encoding="utf-8")
    print(f"已出：{out}（假设、逐月、年度三页是公式，改假设 Excel 自动重算；摘要、情景两页是算好的数）")
    print(f"      {js}（年度数字，check 命令核对正文用）")
    for k, v in sm:
        print(f"  {k}：{v}")
    print("  情景：" + "；".join(f"{s['名称']}（销量×{s['销量']:g}、单价×{s['单价']:g}）第 3 年收入 {BM.wan(s['Y']['营业收入'][2])}，"
                              f"净利润 {BM.wan(s['Y']['净利润'][2])}" for s in sc))
    warn = []
    if Y["营业收入"][0] and Y["营业收入"][2] / Y["营业收入"][0] > 20:
        warn.append(f"第 3 年收入是第 1 年的 {Y['营业收入'][2] / Y['营业收入'][0]:.0f} 倍，增长假设偏高，评委、投资人会追问依据")
    if mt["第3年净利率"] and mt["第3年净利率"] > .4:
        warn.append(f"第 3 年净利率 {mt['第3年净利率']:.0%}，大多数行业做不到，检查支出是不是漏了")
    if sum(sum(p["人数"]) for p in A["人员"]) == 0:
        warn.append("没有人员支出，创始人自己的工资也要算")
    for w in warn:
        print("提示：" + w)
    return 0


NUM = re.compile(r"(-?\d+(?:,\d{3})*(?:\.\d+)?)\s*(亿元|亿|万元|万|元|%|％)")


def to_yuan(n, u):
    x = float(n.replace(",", ""))
    return x * {"亿元": 1e8, "亿": 1e8, "万元": 1e4, "万": 1e4, "元": 1}.get(u, 1)


def cmd_check(a):
    f = hk.need_file(a.file, ".md", ".txt", ".docx")
    if f.suffix.lower() == ".docx":
        from docx import Document
        d = Document(str(f))
        text = "\n".join([p.text for p in d.paragraphs] + [c.text for t in d.tables for r in t.rows for c in r.cells])
    else:
        text = hk.read_text(f)
    data = json.loads(hk.read_text(hk.need_file(a.model, ".json")))
    Y = data["年度"]
    keys = {"收入": "营业收入", "营收": "营业收入", "销售额": "营业收入", "净利润": "净利润", "净利": "净利润",
            "利润": "经营利润", "经营利润": "经营利润", "现金": "年末现金", "人员": "人员支出", "营销": "营销支出", "推广": "营销支出"}
    hits, bad, ok = 0, [], []
    for ln, line in enumerate(text.splitlines(), 1):
        for sent in re.split(r"[。；;！!]", line):
            y = None
            for cl in re.split(r"[，,、]", sent):
                ym = re.search(r"第\s*([一二三123])\s*年|(20\d\d)\s*年", cl)
                if ym:
                    y = "一二三123".index(ym[1]) % 3 if ym[1] else int(ym[2]) - int(data.get("起始年") or 0)
                if y is None or not 0 <= y <= 2:
                    continue
                for kw, col in sorted(keys.items(), key=lambda x: -len(x[0])):
                    k = cl.find(kw)
                    if k < 0:
                        continue
                    m = NUM.search(cl, k)
                    if not m or m[2] in ("%", "％"):
                        break
                    hits += 1
                    want, got = Y[col][y], to_yuan(m[1], m[2])
                    tol = max(abs(want) * .02, 0.5 * {"亿元": 1e6, "亿": 1e6, "万元": 1e4, "万": 1e4}.get(m[2], 1))
                    rec = f"第 {ln} 行：第 {y + 1} 年{kw} 写 {m[0]}，测算是 {BM.wan(want)}"
                    (ok if abs(want - got) <= tol else bad).append(rec)
                    break
    print(f"找到 {hits} 处「第几年 + 收入 / 利润 / 现金… + 金额」，对上 {len(ok)} 处，对不上 {len(bad)} 处")
    for r in bad:
        print("  ✘ " + r)
    for r in ok[:20]:
        print("  ✔ " + r)
    pcts = [m for m in NUM.finditer(text) if m[2] in ("%", "％")]
    sums = []
    for line in text.splitlines():
        ps = [float(m[1]) for m in NUM.finditer(line) if m[2] in ("%", "％")]
        if len(ps) >= 3 and re.search(r"用于|占比|分配|用途|构成|股份|持股", line) and abs(sum(ps) - 100) > .5:
            sums.append(f"「{line.strip()[:40]}…」里的比例加起来是 {sum(ps):g}%")
    for s in sums:
        print("  ✘ " + s)
    if not hits and not pcts:
        print("没找到能核对的数字。正文里写成「第一年收入 120 万元」「2028 年净利润 35 万」这样才能对上。")
    return 1 if bad or sums else 0


def cmd_outline(a):
    print(f"商业计划书提纲（{a.kind or '通用'}）：")
    if a.kind:
        print("侧重：" + KINDS[a.kind])
    for t, d in OUTLINE:
        print(f"\n{t}\n  {d}")
    if a.kind == "创业大赛":
        print("\n（比赛版在「三、产品与服务」后加「创新点」，在「十二」后加「社会效益」）")
    return 0


def doctor():
    import openpyxl
    print(f"Python {sys.version.split()[0]}，openpyxl {openpyxl.__version__}")
    print("这个技能不联网、不用 Key。")
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="bp.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("init", help="出一份财务假设模板（JSON）")
    c.add_argument("--company")
    c.add_argument("--out")
    c = s.add_parser("model", help="按假设算 3 年财务，出带公式的 Excel")
    c.add_argument("file")
    c.add_argument("--scenario", nargs="+", default=[], help="情景：'乐观=1.3x1.1'（销量倍数 x 单价倍数）")
    c.add_argument("--out")
    c = s.add_parser("check", help="核对计划书正文里的数字和测算对不对得上")
    c.add_argument("file")
    c.add_argument("--model", required=True, help="model 命令出的 .json")
    c = s.add_parser("outline", help="计划书提纲")
    c.add_argument("--kind", choices=tuple(KINDS))
    return hk.run(p, {"init": cmd_init, "model": cmd_model, "check": cmd_check, "outline": cmd_outline}, argv)


if __name__ == "__main__":
    sys.exit(main())
