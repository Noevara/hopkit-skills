"""防侵权检索：把产品或技术方案发给 Hopkit 的专利服务，在要上市或出口的国家和地区找还有效、审中的专利，
逐条对比权利要求，标出高 / 中 / 低风险，出防侵权检索报告（Word）和风险对比表。

  doctor              检查运行环境、Hopkit 密钥和专利服务（只查询，不扣费）
  check               检索一次。每次约 ¥30，约 5～7 分钟；费用超过 ¥10，先停下等用户同意后加 --confirm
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

zp.UA = "zhiyan-patent-fto/1.0"
MODEL = "patent-fto"
PRICE = 30.0
MIN_INPUT, MAX_INPUT = 30, 5000
COUNTRIES = {"CN": "中国", "US": "美国", "EP": "欧洲", "JP": "日本", "KR": "韩国", "WO": "PCT"}
NOTE = ("防侵权检索是检索加 AI 对比权利要求得出的风险参考，只看检索时还有效或在审的专利，范围以专利数据库收录的为准，"
        "不保证穷尽；风险高低是程序判断，不是专利代理师或律师出具的侵权分析或不侵权意见。"
        "产品上市、出口、应对警告函等重要决定前，请找专业人士复核。")


def risk_line(res: dict) -> str:
    r = (res.get("stats") or {}).get("risk") or {}
    return f"高风险 {r.get('高', 0)} 件、中风险 {r.get('中', 0)} 件、低风险 {r.get('低', 0)} 件"


def hits(r: dict) -> str:
    return "、".join(f"第 {c} 项" for c in r.get("hit_claims") or [])


def table_md(res: dict, src: str) -> str:
    refs = res.get("references") or []
    st = res.get("stats") or {}
    where = "、".join(COUNTRIES.get(c, c) for c in res.get("countries") or []) or "不限"
    lines = [f"# 防侵权检索风险表：{res.get('title', '')}", "",
             f"检索日期 {date.today().isoformat()}；范围：{where}，只看有效和审中的专利。",
             f"检索 {st.get('searches', 0)} 轮，比对 {st.get('compared', 0)} 篇，找到相关专利 {st.get('found', 0)} 件："
             f"{risk_line(res)}。下面是风险最高的 {len(refs)} 件，逐条对比了权利要求。", ""]
    feats = res.get("features") or []
    if feats:
        lines += ["## 你的产品拆出的技术特征", "", "| 序号 | 技术特征 | 核心 |", "|---|---|---|"]
        lines += [f"| {i} | {cell(f.get('text'))} | {'是' if f.get('core') else ''} |" for i, f in enumerate(feats, 1)]
        lines.append("")
    lines += ["## 风险专利一览", "", "| 序号 | 公开号 | 标题 | 申请人 | 风险 | 可能落入的权利要求 | 相似度 |",
              "|---|---|---|---|---|---|---|"]
    lines += [f"| {r.get('n')} | {cell(r.get('pn')) or '—'} | {cell(r.get('title')) or '—'} | "
              f"{cell('、'.join(r.get('applicants') or [])) or '—'} | {r.get('risk') or '—'} | {hits(r) or '—'} | "
              f"{float(r.get('score') or 0):.2f} |" for r in refs]
    lines.append("")
    for r in refs:
        lines += [f"### {r.get('n')}. {cell(r.get('pn') or r.get('patent_id'))} {cell(r.get('title'))}（{r.get('risk')}风险）", ""]
        if r.get("conclusion"):
            lines += [f"**对比结论**：{r['conclusion']}", ""]
        fs = r.get("features") or []
        if fs:
            lines += ["| 权利要求 | 专利里的技术特征 | 你的产品是否具备 | 你的产品对应的内容 |", "|---|---|---|---|"]
            lines += [f"| {f.get('claim') or '—'} | {cell(f.get('feature'))} | {'具备' if f.get('matched') else '不具备'} | "
                      f"{cell(f.get('ours')) or '—'} |" for f in fs]
            lines.append("")
    lines += ["---", "", f"产品或技术方案来源：{src}", "", NOTE, ""]
    return "\n".join(lines)


def parse_country(raw: str | None) -> list[str]:
    country = [c for c in re.split(r"[,，\s]+", (raw or "CN").upper()) if c]
    bad = [c for c in country if c not in COUNTRIES]
    if not country or bad:
        names = "、".join(f"{k}（{v}）" for k, v in COUNTRIES.items())
        raise UserError(f"--country 只能从这些里选：{names}，多个用逗号隔开")
    return list(dict.fromkeys(country))


def cmd_doctor(a) -> int:
    return zp.doctor({MODEL: ("防侵权检索", PRICE)},
                     (("requests", "requests", "调用专利服务"), ("docx", "python-docx", "读 Word 格式的产品方案")))


def cmd_check(a) -> int:
    text, src = zp.read_text(a.text, a.file)
    if len(text) < MIN_INPUT:
        raise UserError(f"产品或技术方案只有 {len(text)} 字，至少要 {MIN_INPUT} 字：写清楚由哪些部分组成、怎么连接或怎么做")
    if len(text) > MAX_INPUT:
        raise UserError(f"产品或技术方案有 {len(text)} 字，超过 {MAX_INPUT} 字。请压缩成核心结构和做法再查")
    country = parse_country(a.country)
    spec: dict = {"input": text, "lang": a.lang, "country": country}
    if a.title:
        spec["title"] = a.title.strip()[:60]
    out_dir = Path(a.out).expanduser().resolve() if a.out else (src.parent if src else Path.cwd())

    print(f"产品或技术方案 {len(text)} 字；范围：{'、'.join(COUNTRIES[c] for c in country)}，只查有效和审中的专利")
    print(f"费用：每次约 {zhiyan_cost.money(PRICE)}（按次计费，从 Hopkit 余额扣；服务报错、没检索到相关专利不扣费）")
    print("产品方案会发给 Hopkit 的专利服务处理。还没公开的核心技术细节，请自己权衡要不要写进去。")
    key, _ = zp.resolve_key()
    before = zhiyan_cost.account(zp.BASE_URL, key)
    if not zhiyan_cost.check(PRICE, a.confirm, before):
        return 0
    if before and before["balance"] < PRICE:
        raise UserError("余额不够检索一次，请先到 Hopkit 控制台充值")

    print("开始检索：拆技术特征、多轮检索有效专利、逐条对比权利要求、导出报告，约 5～7 分钟，请耐心等待，不要中断……",
          flush=True)
    res = zp.call(MODEL, spec, key, timeout=720)
    report = res.pop("report", None) or {}
    base = zp.safe_name(a.title or res.get("title") or text[:30])
    out_dir.mkdir(parents=True, exist_ok=True)
    files = []
    if report.get("base64"):
        p = zp.unique(out_dir / f"{base}-防侵权检索报告.docx")
        p.write_bytes(base64.b64decode(report["base64"]))
        files.append(p)
    p = zp.unique(out_dir / f"{base}-风险对比表.md")
    p.write_text(table_md(res, src.name if src else "对话里给的文字"), encoding="utf-8")
    files.append(p)
    p = zp.unique(out_dir / f"{base}-检索结果.json")
    p.write_text(json.dumps(res, ensure_ascii=False, indent=1), encoding="utf-8")
    files.append(p)

    refs = res.get("references") or []
    st = res.get("stats") or {}
    print(f"\n检索完成：比对 {st.get('compared', 0)} 篇，找到相关的有效 / 审中专利 {st.get('found', 0)} 件：{risk_line(res)}。")
    high = [r for r in refs if r.get("risk") == "高"]
    for r in (high or refs)[:5]:
        who = "、".join(r.get("applicants") or [])
        print(f"  {r.get('risk')}风险 {r.get('pn') or r.get('patent_id')} {r.get('title') or ''}"
              + (f"（{who}）" if who else "") + (f"，可能落入权利要求{hits(r)}" if hits(r) else ""))
    if refs and not high:
        print("  没有判为高风险的专利。")
    print("生成的文件：")
    for f in files:
        print(f"  {f}")
    zp.report_cost(key, PRICE)
    print(NOTE)
    return 0


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="防侵权检索（按次从 Hopkit 余额扣费）")
    sub = ap.add_subparsers(dest="cmd", required=True)
    sub.add_parser("doctor", help="检查运行环境、密钥和专利服务")
    c = sub.add_parser("check", help="检索有效专利并对比权利要求，约 ¥30 / 次")
    c.add_argument("--text", help="产品或技术方案文字")
    c.add_argument("--file", help="产品或技术方案文件（.txt .md .docx）")
    c.add_argument("--country", default="CN", help="要上市或出口的国家和地区：CN US EP JP KR WO，多个用逗号隔开，默认 CN")
    c.add_argument("--lang", choices=["cn", "en"], default="cn", help="报告语言，默认中文")
    c.add_argument("--title", help="结果文件名用的标题，不写用方案的开头")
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
