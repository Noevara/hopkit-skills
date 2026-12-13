#!/usr/bin/env python3
"""六爻入口的薄包装：调用 liuyao/scripts/run_liuyao.py 的 run()，只输出卦盘表和解读上下文，不改任何排盘算法。

原入口把完整 JSON（约 60KB，规则事实重复两份）打到终端，还默认在当前目录写卦盘 HTML / Markdown；
这里默认不写文件（用户要卦盘网页时才加 --html），终端只给：卦盘表（Markdown）+ 解读上下文（prompt）。

用法：
  liuyao.py --question "问题" --category career --method lines --lines 7,8,8,6,7,8
  liuyao.py --question "问题" --category general --method coins --coins "正反反/正正反/反反反/正反反/正正正/正正反"
  liuyao.py --question "问题" --category general --method auto
  liuyao.py ... --html 卦盘.html     # 另存一份卦盘网页
  liuyao.py --selfcheck
退出码：0 成功；3 问题属于不排盘的高风险类别；1 出错；2 缺参数
"""
import argparse
import json
import sys
import tempfile
from pathlib import Path

LIUYAO = Path(__file__).resolve().parents[1] / "liuyao" / "scripts"
sys.path.insert(0, str(LIUYAO))

from run_liuyao import DOMAINS, run, selfcheck  # noqa: E402
from render_chart import render_html  # noqa: E402
from render_chart_text import render as render_markdown  # noqa: E402


def main():
    ap = argparse.ArgumentParser(description="六爻起卦排盘（文王纳甲）")
    ap.add_argument("--question")
    ap.add_argument("--category", choices=DOMAINS, default="general")
    ap.add_argument("--method", choices=("auto", "lines", "coins"), default="auto")
    ap.add_argument("--lines", help="六个爻值 6/7/8/9，初爻到上爻")
    ap.add_argument("--coins", help="六轮硬币，初爻到上爻，用 / 分隔，如 正反反/正正反/…")
    ap.add_argument("--perspective", choices=("male", "female", "unspecified"), default="unspecified")
    ap.add_argument("--timezone", default="Asia/Shanghai")
    ap.add_argument("--html", type=Path, help="另存卦盘网页到这个路径")
    ap.add_argument("--json", action="store_true", help="输出原入口的完整 JSON（排查问题用）")
    ap.add_argument("--selfcheck", action="store_true")
    args = ap.parse_args()

    if args.selfcheck:
        value = selfcheck()
        print(value["status"])
        for c in value["checks"]:
            if not c["ok"]:
                print(f"✘ {c['name']}：{c.get('error', '')}")
        return 0 if value["ready"] else 1
    if not args.question:
        ap.error("缺少 --question")

    perspective = None if args.perspective == "unspecified" else args.perspective
    with tempfile.TemporaryDirectory() as tmp:  # 原入口一定会写卦盘文件，写到临时目录，用完即删
        try:
            value = run(args.question, args.category, args.method, args.timezone, args.lines, args.coins,
                        perspective, Path(tmp), "chart")
        except (ValueError, KeyError) as exc:
            print(f"错误：{exc}", file=sys.stderr)
            return 1
    value["artifacts"] = {"html": None, "markdown": None}

    if args.json:
        print(json.dumps(value, ensure_ascii=False, indent=2))
        return 3 if value.get("blocked") else 0
    if value.get("blocked"):
        print("⛔ 这个问题属于不排盘的类别，不起卦、不解读，请按 SKILL.md「敏感话题」转向现实帮助。")
        print(json.dumps(value.get("safety", {}), ensure_ascii=False, indent=2))
        return 3

    if args.html:
        args.html.parent.mkdir(parents=True, exist_ok=True)
        args.html.write_text(render_html(value), encoding="utf-8")
        print(f"卦盘网页：{args.html.resolve()}\n")
    cal = value["result"]["calendar"]
    audit = value["result"]["castingAudit"]
    print(f"起卦时间：{cal['localWallClock'][:16].replace('T', ' ')}（{cal['timezone']}）"
          f"　{cal['yearGanzhi']}年 {cal['monthGanzhi']}月 {cal['dayGanzhi']}日 {cal['timeGanzhi']}时　{cal['lunarDateText']}")
    print(f"起卦方式：{audit['method']}　爻值（初爻→上爻）：{','.join(map(str, audit['linesBottomUp']))}\n")
    print(render_markdown(value))
    print("\n---\n\n## 解读上下文（脚本生成，盘面事实以此为准；写法要求以 SKILL.md 为准）\n")
    print(value["prompt"])
    return 0


if __name__ == "__main__":
    sys.exit(main())
