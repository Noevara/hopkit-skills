"""留学申请：选校表核对和比较、截止时间换北京时间、倒排时间表和日历、文书事实核对、导出 Word。

  new 名称 [--csv]
        建 留学申请/名称/，放 申请人.md 和空的 选校表.xlsx（--csv 建成 选校表.csv）；已有的文件不动
  schools [申请文件夹或选校表] [--rate USD=7.12 ...] [--rate-date 2026-11-09]
        核对选校表；没有 ✗ 才写 选校比较.md 和 选校比较.xlsx
  timeline [申请文件夹或选校表] [--notify 6 --essay 4 --docs 3 --submit 1]
        截止时间换北京时间、按周倒排，写 申请时间表.xlsx、申请时间表.ics、材料清单.md
  facts 文书.md --source 申请人.md [--source 原稿.md ...]
        文书里新冒出来、原材料里找不到的数字、年份、机构、奖项、英文专有名词
  docx 文书.md [--kind auto|essay|resume|letter]
        导出 Word（英文文书默认 Times New Roman）
  doctor
        查依赖和时区数据（不联网）

退出码 0 正常（可能带 ⚠ 和 ?），2 有 ✗ 要改（选校表）或有对不上的事实（facts），1 输入写错。
截止时间、天数、语言分差、总花费都由脚本算；AI 只写文字，写完用 zy_life.py check --domain abroad 核对。
"""
from __future__ import annotations

import argparse
import datetime as dt
import re
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import abroad_core as ac  # noqa: E402

UserError = ac.UserError


def today_of(a) -> dt.date:
    s = getattr(a, "today", None)
    if not s:
        return dt.date.today()
    d = ac.parse_date(s)
    if not d:
        raise UserError(f"日期「{s}」认不出来：写成 2026-11-09")
    return d


def app_text(folder: Path) -> str:
    p = folder / ac.APP_MD
    if not p.is_file():
        return ""
    import zy_privacy as zp
    r = zp.read_text_file(p)
    return r[0] if r else ""


def need_table(arg: str | None) -> tuple[Path, Path]:
    folder, table = ac.resolve(arg)
    if not table:
        raise UserError(f"{folder} 里没有 选校表.xlsx 或 选校表.csv：先运行 new 名称，或写选校表的路径")
    return folder, table


def print_table_issues(t: ac.Table) -> None:
    for lv, items in (("✗", t.bad), ("?", t.ask), ("⚠", t.warn)):
        for row, name, msg in items:
            where = f"第 {row} 行 {name}" if row else name
            print(f"  {lv} {where}　{msg}")
    if t.ignored:
        print(f"  ⚠ 这几列不认识，没用上：{'、'.join(t.ignored)}")


def load(a) -> tuple[Path, ac.Table, dict, dt.date]:
    today = today_of(a)
    folder, table = need_table(a.target)
    rates = ac.parse_rates(getattr(a, "rate", None) or [])
    rate_date = (getattr(a, "rate_date", None) or "").strip()
    if rate_date.lower() in ("今天", "today"):
        rate_date = today.isoformat()
    if rates and not rate_date:
        raise UserError("给了汇率就要写是哪天的：加 --rate-date 2026-11-09（汇率每天变，写清日期别人才知道按哪天算的）")
    if rate_date and not ac.parse_date(rate_date):
        raise UserError(f"--rate-date「{rate_date}」认不出来：写成 2026-11-09")
    md = app_text(folder)
    t = ac.check_table(table, md, today, rates, rate_date)
    _, scores = ac.parse_app(md)
    return folder, t, scores, today


# ---------------------------------------------------------------- 命令

def cmd_new(a) -> int:
    name = a.name.strip()
    if not name or len(name) > 30 or re.search(r'[\\/:*?"<>|]', name) or name in (".", ".."):
        raise UserError("名称要是 1～30 个字，不能有 \\ / : * ? \" < > |")
    folder = Path(a.dir).expanduser() / name
    folder.mkdir(parents=True, exist_ok=True)
    made = []
    md = folder / ac.APP_MD
    if md.exists():
        print(f"已经有 {md}，没有改动")
    else:
        md.write_text(ac.APP_TEMPLATE, encoding="utf-8")
        made.append(md)
    have = [folder / n for n in ac.TABLE_NAMES if (folder / n).is_file()]
    tname = ac.TABLE_NAMES[1] if a.csv else ac.TABLE_NAMES[0]
    if have:
        print(f"已经有 {have[0]}，没有改动")
    else:
        ac.write_table_template(folder / tname)
        made.append(folder / tname)
    for f in made:
        print(f"建好了：{f}")
    print(f"下一步：填 申请人.md 和 {tname}（数字都从学校官网抄，贴上链接、写查询日期），填好后运行 schools 核对。")
    return 0


def cmd_schools(a) -> int:
    folder, t, _scores, today = load(a)
    print(f"选校表：{t.path}（{len(t.schools)} 个项目）")
    print_table_issues(t)
    if t.bad:
        print(f"有 {len(t.bad)} 处 ✗ 要先改选校表，改完再运行 schools；没写比较表。")
        return 2
    md, xl = ac.write_compare(t, folder, today)
    print(f"已写：{md}\n      {xl}")
    print()
    print(md.read_text(encoding="utf-8"))
    if t.ask:
        print(f"有 {len(t.ask)} 处 ? 要本人确认：逐条告诉用户，让他打开官网核对后改选校表。")
    return 0


def cmd_timeline(a) -> int:
    folder, t, scores, today = load(a)
    print(f"选校表：{t.path}（{len(t.schools)} 个项目）")
    print_table_issues(t)
    if t.bad:
        print(f"有 {len(t.bad)} 处 ✗ 要先改选校表；没写时间表。")
        return 2
    weeks = {}
    for what, key in (("通知推荐人", "notify"), ("文书定稿", "essay"), ("开成绩单和在读证明", "docs"), ("提交网申", "submit")):
        v = getattr(a, key)
        if v is not None:
            if v < 0 or v > 52:
                raise UserError(f"--{key} 要写 0～52 周（0 表示不排这一项）")
            weeks[what] = v
    steps, warns = ac.plan(t, today, weeks)
    xl, ics, md = ac.write_timeline(t, folder, today, steps, scores)
    for w in warns:
        print(f"  ⚠ {w}")
    print(f"已写：{xl}\n      {ics}（手机日历能导入；截止前一天提醒）\n      {md}")
    print()
    print("| " + " | ".join(ac.TIMELINE_HEAD) + " |")
    print("|" + "---|" * len(ac.TIMELINE_HEAD))
    for r in ac.timeline_rows(steps):
        print("| " + " | ".join(str(c).replace("|", "／") for c in r) + " |")
    return 0


def read_any(p: str) -> str:
    f = Path(p).expanduser()
    if not f.is_file():
        raise UserError(f"找不到文件：{p}")
    import zy_facts
    return zy_facts.read_any(f)


def cmd_facts(a) -> int:
    import zy_facts
    draft = read_any(a.draft)
    srcs = [read_any(s) for s in a.source]
    hits = zy_facts.check_facts(draft, srcs)
    if not hits:
        print("文书里的数字、年份、机构、奖项、英文专有名词，在原材料里都找得到。")
        return 0
    print(f"有 {len(hits)} 处在原材料里找不到，逐条问用户：是真的就让他补进 申请人.md 的「经历要点」，不是就从文书里删掉。")
    for line, kind, v, ctx in hits:
        print(f"- 第 {line} 行 {kind}「{v}」：{ctx}")
    return 2


def cmd_docx(a) -> int:
    import zy_facts
    import zy_privacy as zp
    from zy_docx import md_to_docx
    p = Path(a.file).expanduser()
    if not p.is_file():
        raise UserError(f"找不到文件：{a.file}")
    r = zp.read_text_file(p)
    if not r:
        raise UserError(f"{p.name} 不是文字文件：要 .md 或 .txt")
    kind = a.kind
    if kind == "auto":
        kind = "essay" if zy_facts.is_english(r[0]) else "resume"
    out = Path(a.out).expanduser() if a.out else p.with_suffix(".docx")
    md_to_docx(r[0], out, kind)
    print(f"已导出：{out}")
    return 0


def cmd_doctor(_a) -> int:
    import platform
    print(f"Python {platform.python_version()}（{platform.system()}）")
    ok = True
    for mod, what in (("openpyxl", "读写选校表和比较表"), ("docx", "导出 Word")):
        try:
            m = __import__(mod)
            print(f"  ✓ {'python-docx' if mod == 'docx' else mod} {getattr(m, '__version__', '')}（{what}）".replace(" （", "（"))
        except ImportError:
            ok = False
            print(f"  ✗ 缺 {'python-docx' if mod == 'docx' else mod}（{what}）：重新运行一次 <运行> 会自动安装 requirements.txt 里的包")
    try:
        for name in ("America/New_York", "Europe/London", "Australia/Sydney", ac.BJ_NAME):
            ac.tz(name)
        print("  ✓ 时区数据（截止时间换北京时间、夏令时）")
    except UserError as e:
        ok = False
        print(f"  ✗ {e}")
    for mod in ("zy_life", "zy_privacy", "zy_facts", "quote_check"):
        try:
            __import__(mod)
            print(f"  ✓ {mod}（文字核对）")
        except Exception as e:  # noqa: BLE001
            ok = False
            print(f"  ✗ {mod} 读不出来（{type(e).__name__}）：技能文件不全，重新安装技能")
    print("环境正常。" if ok else "有 ✗ 的项要先处理。")
    return 0 if ok else 1


def main(argv=None) -> int:
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except (AttributeError, ValueError):
            pass
    ap = argparse.ArgumentParser(prog="abroad_tool.py", description="留学申请", formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("new", help="建申请文件夹")
    p.add_argument("name")
    p.add_argument("--dir", default=ac.APP_DIR)
    p.add_argument("--csv", action="store_true", help="选校表建成 选校表.csv")
    for c, h in (("schools", "核对选校表、出比较表"), ("timeline", "倒排时间表、日历、材料清单")):
        p = sub.add_parser(c, help=h)
        p.add_argument("target", nargs="?")
        p.add_argument("--rate", action="append", help="汇率，如 USD=7.12（1 美元换多少人民币）；可写几次")
        p.add_argument("--rate-date", help="汇率是哪天的，写日期或「今天」")
        p.add_argument("--today", help=argparse.SUPPRESS)
        if c == "timeline":
            p.add_argument("--notify", type=int, help="截止前几周通知推荐人（默认 6）")
            p.add_argument("--essay", type=int, help="截止前几周文书定稿（默认 4）")
            p.add_argument("--docs", type=int, help="截止前几周开成绩单和在读证明（默认 3）")
            p.add_argument("--submit", type=int, help="截止前几周提交网申（默认 1）")
    p = sub.add_parser("facts", help="文书事实核对")
    p.add_argument("draft")
    p.add_argument("--source", action="append", required=True)
    p = sub.add_parser("docx", help="导出 Word")
    p.add_argument("file")
    p.add_argument("--kind", default="auto", choices=["auto", "essay", "resume", "letter"])
    p.add_argument("--out")
    sub.add_parser("doctor")
    a = ap.parse_args(argv)
    try:
        return {"new": cmd_new, "schools": cmd_schools, "timeline": cmd_timeline, "facts": cmd_facts,
                "docx": cmd_docx, "doctor": cmd_doctor}[a.cmd](a)
    except UserError as e:
        print(f"✗ {e}")
        return 1


if __name__ == "__main__":
    sys.exit(main())
