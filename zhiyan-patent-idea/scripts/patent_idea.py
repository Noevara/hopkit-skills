"""技术想法快查：把技术手段发给 Hopkit 的专利服务，找最相似的 10 或 20 件专利，标出和你的做法相似的原文段落，出查新报告（Word）。

  doctor              检查运行环境、Hopkit 密钥和专利服务（只查询，不扣费）
  check               快查一次。每次约 ¥10，约 1 分钟；余额不够或费用超过 ¥10 时先停下，用户同意后加 --confirm
"""

from __future__ import annotations

import argparse
import base64
import json
import re
import sys
from datetime import date
from pathlib import Path

import zhiyan_cost
import zy_patent as zp
from zy_patent import UserError, cell

zp.UA = "zhiyan-patent-idea/1.0"
MODEL = "patent-idea"
PRICE = 10.0
MIN_INPUT, MAX_INPUT = 50, 2000  # 服务要求技术手段 50～2000 字
NOTE = ("想法快查是按技术手段做的相似专利检索和片段比对，帮你在动手前看看有没有人做过；"
        "不是查新机构的正式报告，也不是专利代理师的法律意见，检索范围以专利数据库收录的为准。"
        "要申请专利，建议再做一次专利查新逐条对比技术特征，并请专利代理师复核。")
LABELS = (("problem", "技术问题"), ("means", "技术手段"), ("effect", "技术效果"))


def pct(p: dict) -> str:
    return f"{round(float(p.get('score') or 0) * 100)}%"


def table_md(out: dict, src: str) -> str:
    pats = out.get("patents") or []
    lines = [f"# 技术想法快查：{out.get('title', '')}", "", f"检索日期 {date.today().isoformat()}，"
             f"找到 {len(pats)} 件相似专利，按相似度从高到低排。", ""]
    if out.get("verdict"):
        lines += ["## 初步结论", "", out["verdict"], ""]
    lines += ["## 相似专利", "", "| 序号 | 公开号 | 标题 | 申请人 | 公开日 | 相似度 |", "|---|---|---|---|---|---|"]
    lines += [f"| {p.get('n')} | {cell(p.get('pn'))} | {cell(p.get('title')) or '—'} | {cell(p.get('owner')) or '—'} "
              f"| {p.get('date') or '—'} | {pct(p)} |" for p in pats]
    lines.append("")
    for p in pats:
        hits = p.get("means_match") or []
        if not any(p.get(k) for k, _ in LABELS) and not hits:
            continue
        lines += [f"### {p.get('n')}. {cell(p.get('pn'))} {cell(p.get('title'))}".rstrip(), ""]
        lines += [f"- {name}：{cell(p.get(k))}" for k, name in LABELS if p.get(k)]
        lines += [f"- 和你的技术手段相似的原文（{h.get('part')}第 {h.get('n')} 段）：{cell(h.get('text'))}" for h in hits]
        lines += [f"- 和你的技术效果相似的原文（{h.get('part')}第 {h.get('n')} 段）：{cell(h.get('text'))}"
                  for h in p.get("effect_match") or []]
        lines.append("")
    lines += ["---", "", f"技术手段来源：{src}", "", NOTE, ""]
    return "\n".join(lines)


def cmd_doctor(a) -> int:
    return zp.doctor({MODEL: ("技术想法快查", PRICE)},
                     (("requests", "requests", "调用专利服务"), ("docx", "python-docx", "读 Word 格式的技术手段")))


def cmd_check(a) -> int:
    text, src = zp.read_text(a.text, a.file)
    if len(text) < MIN_INPUT:
        raise UserError(f"技术手段只有 {len(text)} 字，至少要 {MIN_INPUT} 字：写清楚用了哪些部件或步骤、怎么做")
    if len(text) > MAX_INPUT:
        raise UserError(f"技术手段有 {len(text)} 字，超过 {MAX_INPUT} 字。请压缩成核心做法再查")
    effect = (a.effect or "").strip()
    if len(effect) > MAX_INPUT:
        raise UserError(f"技术效果有 {len(effect)} 字，超过 {MAX_INPUT} 字")
    country = [c for c in re.split(r"[,，\s]+", (a.country or "").upper()) if c]
    if any(not re.fullmatch(r"[A-Z]{2}", c) for c in country):
        raise UserError("--country 要写两位代码，比如 CN、US、EP、WO，多个用逗号隔开")
    spec: dict = {"input": text, "limit": a.limit}
    if effect:
        spec["effect"] = effect
    if country:
        spec["country"] = country
    if a.title:
        spec["title"] = a.title.strip()[:60]
    out_dir = Path(a.out).expanduser().resolve() if a.out else (src.parent if src else Path.cwd())

    print(f"技术手段 {len(text)} 字" + (f"，技术效果 {len(effect)} 字" if effect else "")
          + f"；找 {a.limit} 件相似专利；范围：{'、'.join(country) if country else '不限国家和地区'}")
    print(f"费用：每次约 {zhiyan_cost.money(PRICE)}（按次计费，从 Hopkit 余额扣；服务报错、没找到相似专利不扣费）")
    print("技术手段会发给 Hopkit 的专利服务处理。还没公开的核心技术细节，请自己权衡要不要写进去。")
    key, _ = zp.resolve_key()
    before = zhiyan_cost.account(zp.BASE_URL, key)
    if not zhiyan_cost.check(PRICE, a.confirm, before):
        return 0
    if before and before["balance"] < PRICE:
        raise UserError("余额不够快查一次，请先到 Hopkit 控制台充值")

    print("开始快查：检索相似专利、比对技术手段、导出报告约 1 分钟，请耐心等待，不要中断……", flush=True)
    res = zp.call(MODEL, spec, key, timeout=360)
    report = res.pop("report", None) or {}
    base = zp.safe_name(a.title or res.get("title") or text[:30])
    out_dir.mkdir(parents=True, exist_ok=True)
    files = []
    if report.get("base64"):
        p = zp.unique(out_dir / f"{base}-想法查新报告.docx")
        p.write_bytes(base64.b64decode(report["base64"]))
        files.append(p)
    p = zp.unique(out_dir / f"{base}-相似专利.md")
    p.write_text(table_md(res, src.name if src else "对话里给的文字"), encoding="utf-8")
    files.append(p)
    p = zp.unique(out_dir / f"{base}-快查结果.json")
    p.write_text(json.dumps(res, ensure_ascii=False, indent=1), encoding="utf-8")
    files.append(p)

    pats = res.get("patents") or []
    hit = [x for x in pats if x.get("means_match")]
    print(f"\n快查完成：找到 {len(pats)} 件相似专利，其中 {len(hit)} 件有和你的技术手段相似的原文段落。")
    if res.get("verdict"):
        print("初步结论：" + res["verdict"])
    for x in pats[:5]:
        print(f"  {x.get('n')}. {x.get('pn')} {x.get('title') or ''}（相似度 {pct(x)}）")
    print("生成的文件：")
    for f in files:
        print(f"  {f}")
    zp.report_cost(key, PRICE)
    print(NOTE)
    return 0


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="技术想法快查（按次从 Hopkit 余额扣费）")
    sub = ap.add_subparsers(dest="cmd", required=True)
    sub.add_parser("doctor", help="检查运行环境、密钥和专利服务")
    c = sub.add_parser("check", help="快查相似专利，约 ¥10 / 次")
    c.add_argument("--text", help="技术手段文字")
    c.add_argument("--file", help="技术手段文件（.txt .md .docx）")
    c.add_argument("--effect", help="技术效果（可选），写了会多找效果相似的段落")
    c.add_argument("--country", help="只查这些国家或地区，两位代码用逗号隔开，如 CN,US；不写不限")
    c.add_argument("--limit", type=int, choices=[10, 20], default=10, help="找几件相似专利")
    c.add_argument("--title", help="结果文件名用的标题，不写用技术手段的开头")
    c.add_argument("--out", help="结果放哪个文件夹，默认放在文件旁边（给文字的放当前文件夹）")
    c.add_argument("--confirm", action="store_true", help="程序停下请用户确认费用时，用户同意后加上")
    a = ap.parse_args(argv)
    try:
        return {"doctor": cmd_doctor, "check": cmd_check}[a.cmd](a)
    except UserError as e:
        print(f"✗ {e}")
        return 2
    except KeyboardInterrupt:
        print("已中断。已经提交的话可能已扣费，请到 Hopkit 控制台「使用日志」查看。")
        return 3


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    sys.exit(main())
