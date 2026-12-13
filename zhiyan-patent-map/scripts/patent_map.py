"""技术领域专利地图：给几个技术关键词，统计这个领域的专利申请——年度趋势、主要申请人、国家地区、技术分类（IPC 小类）、
法律状态，出带图表的 Excel、md 和一张 PNG 总览图。

  doctor              检查运行环境、Hopkit 密钥和专利服务（只查询，不扣费）
  map                 出一张专利地图。每次约 ¥3，没检索到专利的不扣
"""

from __future__ import annotations

import argparse
import json
import sys
from datetime import date
from pathlib import Path

import map_draw
import zhiyan_cost
import zy_patent as zp
from zy_patent import UserError

zp.UA = "zhiyan-patent-map/1.0"
MODEL = "patent-map"
PRICE = 3.0
TIMEOUT = 90
MAX_INPUT = 300
YEARS = (5, 10, 20)


def cmd_doctor(a) -> int:
    return zp.doctor({MODEL: ("专利地图", PRICE)},
                     (("requests", "requests", "调用专利服务"), ("openpyxl", "openpyxl", "生成带图表的 Excel"),
                      ("matplotlib", "matplotlib", "画总览图"), ("docx", "python-docx", "读 Word 里的关键词")))


def year(v: str | None, name: str) -> int | None:
    if not v:
        return None
    if not (v.isdigit() and len(v) == 4):
        raise UserError(f"{name}要写成四位年份，如 2015")
    return int(v)


def cmd_map(a) -> int:
    kw = " ".join((zp.read_text(a.text, a.file)[0] if (a.text or a.file) else "").split())
    if not kw:
        raise UserError('请给出技术关键词：--text "热失控/\\"thermal runaway\\" 锂电池"')
    if len(kw) > MAX_INPUT:
        raise UserError(f"关键词太长（{len(kw)} 字），请压缩到 {MAX_INPUT} 字以内")
    spec: dict = {"keywords": kw}
    start, end = year(a.since, "--since "), year(a.until, "--until ")
    if a.years:
        start = date.today().year - a.years + 1
    if start:
        spec["from"] = start
    if end:
        spec["to"] = end
    out_dir = Path(a.out).expanduser().resolve() if a.out else (Path(a.file).expanduser().resolve().parent if a.file else Path.cwd())

    print(f"关键词：{kw}" + (f"；申请年份 {start or ''}～{end or ''}" if start or end else "；不限年份"))
    print(f"费用：每次约 {zhiyan_cost.money(PRICE)}（按次计费，从 Hopkit 余额扣；没检索到专利的不扣）")
    key, _ = zp.resolve_key()
    before = zhiyan_cost.account(zp.BASE_URL, key)
    if not zhiyan_cost.check(PRICE, a.confirm, before):
        return 0
    print("检索统计中（一般十几秒）……", flush=True)
    res = zp.call(MODEL, spec, key, timeout=TIMEOUT)

    base = zp.safe_name(a.title or map_draw.short_term(res.get("keywords"), 30))
    out_dir.mkdir(parents=True, exist_ok=True)
    x = zp.unique(out_dir / f"{base}-专利地图.xlsx")
    map_draw.write_xlsx(x, res)
    files = [x]
    png = zp.unique(out_dir / f"{base}-专利地图.png")
    drawn = False
    try:
        drawn = map_draw.draw_png(png, res)
        if not drawn:
            print("  ⚠ 这台电脑没找到中文字体，没画总览图；Excel 里有图表")
    except Exception as e:  # noqa: BLE001  画图失败不影响表格
        print(f"  ⚠ 总览图没画出来（{type(e).__name__}），Excel 里有图表")
    md = zp.unique(out_dir / f"{base}-专利地图.md")
    md.write_text(map_draw.table_md(res, png=png.name if drawn else ""), encoding="utf-8")
    files.append(md)
    if drawn:
        files.append(png)
    js = zp.unique(out_dir / f"{base}-专利地图.json")
    js.write_text(json.dumps(res, ensure_ascii=False, indent=1), encoding="utf-8")
    files.append(js)

    print("\n" + map_draw.summary_text(res))
    print("\n生成的文件：")
    for f in files:
        print(f"  {f}")
    zp.report_cost(key, PRICE)
    return 0


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="技术领域专利地图（按次从 Hopkit 余额扣费）")
    sub = ap.add_subparsers(dest="cmd", required=True)
    sub.add_parser("doctor", help="检查运行环境、密钥和专利服务")
    m = sub.add_parser("map", help="统计一个技术领域的专利申请，约 ¥3 / 次")
    m.add_argument("--text", help='技术关键词：空格隔开的都要出现，/ 连起来的是同一个意思的几种说法，如 热失控/"thermal runaway" 锂电池')
    m.add_argument("--file", help="写着关键词的文件（.txt .md .docx）")
    m.add_argument("--years", type=int, choices=YEARS, help="只统计近几年申请的：5、10 或 20")
    m.add_argument("--since", help="只统计这一年及以后申请的，四位年份")
    m.add_argument("--until", help="只统计这一年及以前申请的，四位年份")
    m.add_argument("--title", help="结果文件名用的标题，不写用关键词")
    m.add_argument("--out", help="结果放哪个文件夹，默认当前文件夹（给文件的放文件旁边）")
    m.add_argument("--confirm", action="store_true", help="程序停下请用户确认费用时，用户同意后加上")
    a = ap.parse_args(argv)
    try:
        return {"doctor": cmd_doctor, "map": cmd_map}[a.cmd](a)
    except UserError as e:
        print(f"✗ {e}")
        return 2
    except KeyboardInterrupt:
        print("已中断。如果已经出了结果可能已扣费，请到 Hopkit 控制台「使用日志」查看。")
        return 3


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    sys.exit(main())
