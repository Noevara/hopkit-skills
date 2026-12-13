"""专利交底书起草：把技术方案发给 Hopkit 的专利服务，提炼技术要点、检索相关专利写背景技术，生成技术交底书初稿（Word）。

  doctor              检查运行环境、Hopkit 密钥和专利服务（只查询，不扣费）
  draft               起草交底书。每次约 ¥20，先停下请用户同意，加 --confirm 才开始；约 2～3 分钟
"""

from __future__ import annotations

import argparse
import base64
import json
import sys
from datetime import date
from pathlib import Path

import zhiyan_cost
import zy_patent as zp
from zy_patent import UserError, cell

zp.UA = "zhiyan-patent-disclosure/1.0"
MODEL = "patent-disclosure"
PRICE = 20.0
MIN_INPUT, MAX_INPUT = 100, 5000
BLANKS = "撰写人、电话、邮箱、发明人、时间"
NOTE = ("交底书是 AI 按技术方案起草的初稿，背景技术里引用的专利由检索得出，不保证穷尽；"
        "不是专利代理师撰写的申请文件。提交前请发明人逐段核对、补全，再交给专利代理师。")
POINT_NAMES = (("subject", "主题和改进点"), ("field", "应用领域"), ("tech_problem", "要解决的技术问题"),
               ("background", "背景"), ("mechanism", "技术手段"), ("outcome", "技术效果"),
               ("embodiment", "实施方式"), ("others", "其他"))


def points_md(out: dict, src: str) -> str:
    lines = [f"# 技术交底书要点：{out.get('title', '')}", "", f"起草日期 {date.today().isoformat()}", "",
             f"Word 初稿开头的{BLANKS}是空着的，请发明人自己填写。", "", "## 从技术方案提炼的要点", ""]
    pts = out.get("points") or {}
    for k, name in POINT_NAMES:
        v = pts.get(k)
        if isinstance(v, list):
            v = "；".join(str(x) for x in v if x)
        if v:
            lines += [f"### {name}", "", str(v).strip(), ""]
    cites = out.get("citations") or []
    if cites:
        lines += ["## 背景技术引用的专利", "", "| 序号 | 公开号 | 标题 | 申请人 |", "|---|---|---|---|"]
        lines += [f"| {c.get('n')} | {cell(c.get('pn'))} | {cell(c.get('title')) or '—'} | {cell(c.get('applicants')) or '—'} |"
                  for c in cites]
        lines.append("")
    if out.get("text"):
        lines += ["## 交底书全文（与 Word 相同，便于查看）", "", out["text"], ""]
    lines += ["---", "", f"技术方案来源：{src}", "", NOTE, ""]
    return "\n".join(lines)


def cmd_doctor(a) -> int:
    return zp.doctor({MODEL: ("专利交底书起草", PRICE)},
                     (("requests", "requests", "调用专利服务"), ("docx", "python-docx", "读 Word 格式的技术方案")))


def cmd_draft(a) -> int:
    text, src = zp.read_text(a.text, a.file)
    if len(text) < MIN_INPUT:
        raise UserError(f"技术方案只有 {len(text)} 字，至少要 {MIN_INPUT} 字：写清楚要解决什么问题、"
                        "由哪些部分组成、怎么连接或怎么做、达到什么效果（建议 200 字以上）")
    if len(text) > MAX_INPUT:
        raise UserError(f"技术方案有 {len(text)} 字，超过 {MAX_INPUT} 字。请压缩成核心方案再起草")
    spec = {"input": text, "lang": "en" if a.lang == "en" else "cn"}
    if a.title:
        spec["title"] = a.title.strip()[:60]
    out_dir = Path(a.out).expanduser().resolve() if a.out else (src.parent if src else Path.cwd())

    print(f"技术方案 {len(text)} 字；交底书语言：{'英文' if spec['lang'] == 'en' else '中文'}")
    print(f"费用：每次约 {zhiyan_cost.money(PRICE)}（按次计费，从 Hopkit 余额扣；服务报错、没生成出来不扣费）")
    print("技术方案会发给 Hopkit 的专利服务处理。还没公开的核心技术细节，请自己权衡要不要写进去。")
    key, _ = zp.resolve_key()
    before = zhiyan_cost.account(zp.BASE_URL, key)
    if not zhiyan_cost.check(PRICE, a.confirm, before):
        return 0
    if before and before["balance"] < PRICE:
        raise UserError("余额不够起草一次交底书，请先到 Hopkit 控制台充值")

    print("开始起草：提炼要点、检索背景技术、写交底书要 2～3 分钟，请耐心等待，不要中断……", flush=True)
    res = zp.call(MODEL, spec, key, timeout=600)
    report = res.pop("report", None) or {}
    base = zp.safe_name(res.get("title") or text[:30])
    out_dir.mkdir(parents=True, exist_ok=True)
    files = []
    if report.get("base64"):
        p = zp.unique(out_dir / f"{base}-技术交底书.docx")
        p.write_bytes(base64.b64decode(report["base64"]))
        files.append(p)
    p = zp.unique(out_dir / f"{base}-交底书要点.md")
    p.write_text(points_md(res, src.name if src else "对话里给的文字"), encoding="utf-8")
    files.append(p)
    p = zp.unique(out_dir / f"{base}-交底书结果.json")
    p.write_text(json.dumps(res, ensure_ascii=False, indent=1), encoding="utf-8")
    files.append(p)

    cites = res.get("citations") or []
    print(f"\n交底书初稿完成：{res.get('title', '')}，全文约 {len(res.get('text') or '')} 字，背景技术引用 {len(cites)} 件专利。")
    for c in cites[:10]:
        print(f"  [{c.get('n')}] {c.get('pn')} {c.get('title') or ''}")
    print(f"开头的{BLANKS}空着，请发明人自己填写。")
    print("生成的文件：")
    for f in files:
        print(f"  {f}")
    zp.report_cost(key, PRICE)
    print(NOTE)
    return 0


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="专利交底书起草（按次从 Hopkit 余额扣费）")
    sub = ap.add_subparsers(dest="cmd", required=True)
    sub.add_parser("doctor", help="检查运行环境、密钥和专利服务")
    d = sub.add_parser("draft", help="起草技术交底书，约 ¥20 / 次")
    d.add_argument("--text", help="技术方案文字")
    d.add_argument("--file", help="技术方案文件（.txt .md .docx）")
    d.add_argument("--title", help="结果文件名用的标题，不写用交底书里的发明名称")
    d.add_argument("--lang", choices=["cn", "en"], default="cn", help="交底书语言")
    d.add_argument("--out", help="结果放哪个文件夹，默认放在方案文件旁边（给文字的放当前文件夹）")
    d.add_argument("--confirm", action="store_true", help="用户同意费用后加上")
    a = ap.parse_args(argv)
    try:
        return {"doctor": cmd_doctor, "draft": cmd_draft}[a.cmd](a)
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
