"""专利技能共用：创新方案探索（TRIZ）和研发降本。两个技能调同一个按次计费的 patent-solution，研发降本多传 goal=cost。

写一个技术问题 → 推荐的解决思路 → 几个技术方向 → 每个方向 2～3 个具体方案（TRIZ 原理新提出的，或参考已有专利的），
约 5 分钟。服务不出 Word，这里按结果排一份 Word 和 md。入口脚本：patent_solution.py、patent_cost.py。
"""

from __future__ import annotations

import argparse
import json
import sys
from datetime import date
from pathlib import Path

import zhiyan_cost
import zy_patent as zp
from zy_patent import UserError, cell

MODEL = "patent-solution"
PRICE = 15.0
MIN_INPUT = 15
MAX_ISSUE = 500        # 服务对技术问题的上限
COST_HINT_LEN = 46     # 研发降本时服务会在问题前加一句降本要求，占掉这么多字
NOTE = ("方案是 AI 结合专利数据库和 TRIZ 方法给出的思路参考，没有经过实验验证；性能、成本、安全性请自己核算和测试。"
        "参考专利可能还在保护期，照着参考专利去做之前，请先做一次防侵权检索。")


class Kind:
    def __init__(self, cost: bool):
        self.cost = cost
        self.name = "研发降本" if cost else "创新方案探索"
        self.file = "研发降本方案" if cost else "创新方案"
        self.what = "降本对象和要求" if cost else "技术问题"
        self.max = MAX_ISSUE - (COST_HINT_LEN if cost else 0)
        self.ua = "zhiyan-patent-cost/1.0" if cost else "zhiyan-patent-solution/1.0"


def report_md(res: dict, k: Kind, src: str) -> str:
    sols = res.get("solutions") or []
    new = sum(1 for s in sols if s.get("new"))
    head = "研发降本方案" if k.cost else "创新方案探索"
    lines = [f"# {head}：{res.get('title', '')}", "",
             f"生成日期 {date.today().isoformat()}；围绕 {len(res.get('directions') or [])} 个技术方向给出 {len(sols)} 个方案"
             f"（新提出 {new} 个，参考已有专利 {len(sols) - new} 个）。", ""]
    if res.get("problem"):
        lines += ["## 要解决的问题", "", res["problem"], ""]
    if res.get("ideas"):
        lines += ["## 推荐的解决思路", ""] + [f"- {x}" for x in res["ideas"]] + [""]
    dirs = res.get("directions") or []
    if dirs:
        lines += ["## 技术方向", "", "| 序号 | 方向 | 要达到的目标 | 大致做法 |", "|---|---|---|---|"]
        lines += [f"| {i} | {cell(d.get('name')) or '—'} | {cell(d.get('target')) or '—'} | {cell(d.get('approach')) or '—'} |"
                  for i, d in enumerate(dirs, 1)]
        lines.append("")
    lines += ["## 方案一览", "", "| 序号 | 方案 | 所属方向 | 来源 |", "|---|---|---|---|"]
    lines += [f"| {s.get('n')} | {cell(s.get('title'))} | {cell(s.get('direction')) or '—'} | "
              f"{'新提出' if s.get('new') else '参考已有专利'} |" for s in sols]
    lines.append("")
    for s in sols:
        lines += [f"## 方案 {s.get('n')}：{s.get('title') or ''}", ""]
        if s.get("direction"):
            lines += [f"所属方向：{s['direction']}", ""]
        if s.get("contradiction"):
            lines += [f"**要解决的矛盾**：{s['contradiction']}", ""]
        if s.get("content"):
            lines += [s["content"], ""]
        if s.get("improvements"):
            lines += ["**还可以怎么改进**", ""] + [f"- {x}" for x in s["improvements"]] + [""]
        refs = s.get("references") or []
        if refs:
            lines += ["**参考专利**", "", "| 公开号 | 标题 | 申请人 | 公开日 | 要点 |", "|---|---|---|---|---|"]
            lines += [f"| {cell(x.get('pn')) or '—'} | {cell(x.get('title')) or '—'} | {cell(x.get('applicant')) or '—'} | "
                      f"{cell(x.get('pbd')) or '—'} | {cell(x.get('summary')) or '—'} |" for x in refs]
            lines.append("")
    lines += ["---", "", f"{k.what}来源：{src}", "", NOTE, ""]
    return "\n".join(lines)


def cmd_doctor(k: Kind) -> int:
    return zp.doctor({MODEL: (k.name, PRICE)},
                     (("requests", "requests", "调用专利服务"), ("docx", "python-docx", "读写 Word")))


def cmd_check(a, k: Kind) -> int:
    text, src = zp.read_text(a.text, a.file)
    text = " ".join(text.split())
    if len(text) < MIN_INPUT:
        raise UserError(f"{k.what}只有 {len(text)} 字，至少要 {MIN_INPUT} 字：要解决什么、现在卡在哪")
    if len(text) > k.max:
        raise UserError(f"{k.what}有 {len(text)} 字，超过 {k.max} 字。服务只收一段核心问题，请压缩后再试")
    spec: dict = {"input": text, "lang": a.lang}
    if k.cost:
        spec["goal"] = "cost"
    if a.title:
        spec["title"] = a.title.strip()[:60]
    out_dir = Path(a.out).expanduser().resolve() if a.out else (src.parent if src else Path.cwd())

    print(f"{k.what} {len(text)} 字；{k.name}，给出约 3 个技术方向、6～9 个方案")
    print(f"费用：每次约 {zhiyan_cost.money(PRICE)}（按次计费，从 Hopkit 余额扣；服务报错、没出方案不扣费）")
    print("问题描述会发给 Hopkit 的专利服务处理。还没公开的核心技术细节，请自己权衡要不要写进去。")
    key, _ = zp.resolve_key()
    before = zhiyan_cost.account(zp.BASE_URL, key)
    if not zhiyan_cost.check(PRICE, a.confirm, before):
        return 0
    if before and before["balance"] < PRICE:
        raise UserError(f"余额不够做一次{k.name}，请先到 Hopkit 控制台充值")

    print("开始：找解决思路、技术方向和每个方向的具体方案，约 5 分钟，请耐心等待，不要中断……", flush=True)
    res = zp.call(MODEL, spec, key, timeout=720)
    base = zp.safe_name(a.title or res.get("title") or text[:30])
    out_dir.mkdir(parents=True, exist_ok=True)
    md = report_md(res, k, src.name if src else "对话里给的文字")
    files = []
    try:
        from zy_docx import md_to_docx
        p = zp.unique(out_dir / f"{base}-{k.file}.docx")
        md_to_docx(md, p, kind="resume")
        files.append(p)
    except Exception as e:  # Word 排版出错不影响 md 和 json，已经扣费的结果不能丢
        print(f"⚠ Word 没有生成（{type(e).__name__}），方案都在 md 里")
    p = zp.unique(out_dir / f"{base}-{k.file}.md")
    p.write_text(md, encoding="utf-8")
    files.append(p)
    p = zp.unique(out_dir / f"{base}-方案结果.json")
    p.write_text(json.dumps(res, ensure_ascii=False, indent=1), encoding="utf-8")
    files.append(p)

    sols = res.get("solutions") or []
    new = sum(1 for s in sols if s.get("new"))
    print(f"\n完成：围绕 {len(res.get('directions') or [])} 个技术方向给出 {len(sols)} 个方案"
          f"（新提出 {new} 个，参考已有专利 {len(sols) - new} 个）。")
    for s in sols:
        print(f"  {s.get('n')}. {s.get('title')}" + (f"（{s['direction']}）" if s.get("direction") else ""))
    print("生成的文件：")
    for f in files:
        print(f"  {f}")
    zp.report_cost(key, PRICE)
    print(NOTE)
    return 0


def main(cost: bool, argv=None) -> int:
    k = Kind(cost)
    zp.UA = k.ua
    ap = argparse.ArgumentParser(description=f"{k.name}（按次从 Hopkit 余额扣费）")
    sub = ap.add_subparsers(dest="cmd", required=True)
    sub.add_parser("doctor", help="检查运行环境、密钥和专利服务")
    c = sub.add_parser("check", help=f"出方案，约 {zhiyan_cost.money(PRICE)} / 次")
    c.add_argument("--text", help=f"{k.what}文字")
    c.add_argument("--file", help=f"{k.what}文件（.txt .md .docx）")
    c.add_argument("--lang", choices=["cn", "en"], default="cn", help="结果语言，默认中文")
    c.add_argument("--title", help="结果文件名用的标题，不写用问题的开头")
    c.add_argument("--out", help="结果放哪个文件夹，默认放在文件旁边（给文字的放当前文件夹）")
    c.add_argument("--confirm", action="store_true", help="程序停下请用户确认费用时，用户同意后加上")
    a = ap.parse_args(argv)
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    try:
        return cmd_doctor(k) if a.cmd == "doctor" else cmd_check(a, k)
    except UserError as e:
        print(f"✗ {e}")
        return 2
    except KeyboardInterrupt:
        print("已中断。已经提交的话可能已扣费，请到 Hopkit 控制台「使用日志」查看。")
        return 3
