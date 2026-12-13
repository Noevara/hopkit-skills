"""专利状态速查：给公开号，逐件查法律状态（有效、失效、审中，未缴年费、期限届满等）和同族，出 Excel 和 md 一览表。

  doctor              检查运行环境、Hopkit 密钥和专利服务（只查询，不扣费）
  check               查一批专利。每件约 ¥1.8，没找到、号码不对的那件不扣；一次最多 20 件
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from datetime import date
from pathlib import Path

import zhiyan_cost
import zy_patent as zp
from zy_patent import UserError, cell

zp.UA = "zhiyan-patent-status/1.0"
MODEL = "patent-status"
PRICE = 1.8
MAX_PATENTS = 20
TIMEOUT = 90
SPLIT = re.compile(r"[\s,，;；、]+")
SKIP = re.compile(r"^(公开号|公告号|专利号|pn)[:：]?$", re.I)
PN = re.compile(r"[A-Za-z]{2}[A-Za-z0-9.\-]{3,30}")
NOTE = ("法律状态和同族来自专利数据库，有更新延迟；「失效」「有效」是数据库的归类，"
        "维权、交易、投资等重要决定前，请到国家知识产权局等官方系统核对，并请专利代理师复核。")
COLS = ("你填的号码", "公开号", "标题", "申请人", "公开日", "申请号", "法律状态", "法律事件", "状态日期", "其他事件",
        "简单同族件数", "扩展同族件数", "同族分布", "同族成员", "说明")


def split_numbers(text: str) -> list[str]:
    seen, out = set(), []
    for x in SPLIT.split(text or ""):
        x = x.strip()
        if x and not SKIP.match(x) and x.upper() not in seen:
            seen.add(x.upper())
            out.append(x)
    return out


def countries(fam: dict) -> str:
    return "、".join(f"{c} {n}" for c, n in (fam.get("countries") or {}).items())


def row(q: str, d: dict) -> list:
    if "error" in d:
        return [q] + [""] * 13 + [d["error"]]
    lg, fam = d.get("legal") or {}, d.get("family") or {}
    note = "同号的其他文本：" + "、".join(d["others"]) if d.get("others") else ""
    return [q, d.get("pn", ""), d.get("title", ""), "、".join(d.get("applicants") or []), d.get("pub_date", ""),
            d.get("application_no", ""), "、".join(lg.get("status") or []), "、".join(lg.get("events") or []),
            lg.get("date", ""), "、".join(lg.get("flags") or []), fam.get("count", 0), fam.get("extended", 0),
            countries(fam), "、".join(fam.get("members") or []), note]


def table_md(rows: list[tuple[str, dict]]) -> str:
    ok = [(q, d) for q, d in rows if "error" not in d]
    lines = ["# 专利状态速查", "", f"查询日期 {date.today().isoformat()}，共 {len(rows)} 件，查到 {len(ok)} 件。", "",
             "| 序号 | 公开号 | 标题 | 申请人 | 法律状态 | 法律事件 | 状态日期 | 同族 |", "|---|---|---|---|---|---|---|---|"]
    for i, (q, d) in enumerate(rows, 1):
        if "error" in d:
            lines.append(f"| {i} | {cell(q)} | {cell(d['error'])} | — | — | — | — | — |")
            continue
        lg, fam = d.get("legal") or {}, d.get("family") or {}
        flags = "（" + "、".join(lg["flags"]) + "）" if lg.get("flags") else ""
        lines.append(f"| {i} | {cell(d.get('pn'))} | {cell(d.get('title')) or '—'} | "
                     f"{cell('、'.join(d.get('applicants') or [])) or '—'} | {cell('、'.join(lg.get('status') or [])) or '—'}{flags} | "
                     f"{cell('、'.join(lg.get('events') or [])) or '—'} | {lg.get('date') or '—'} | "
                     f"{fam.get('count', 0)} 件{('：' + countries(fam)) if fam.get('countries') else ''} |")
    lines.append("")
    for q, d in ok:
        fam = d.get("family") or {}
        if fam.get("members"):
            more = f"（只列前 {len(fam['members'])} 件）" if fam.get("count", 0) > len(fam["members"]) else ""
            lines += [f"### {cell(d.get('pn'))} 的同族{more}", "", "、".join(fam["members"]), ""]
    lines += ["---", "", NOTE, ""]
    return "\n".join(lines)


def write_xlsx(path: Path, rows: list[tuple[str, dict]]) -> None:
    import openpyxl
    from openpyxl.styles import Alignment, Font

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "专利状态"
    ws.append(COLS)
    for c in ws[1]:
        c.font = Font(bold=True)
    for q, d in rows:
        ws.append(row(q, d))
    for col, w in zip("ABCDEFGHIJKLMNO", (16, 16, 36, 24, 12, 18, 10, 14, 12, 10, 8, 8, 24, 40, 30)):
        ws.column_dimensions[col].width = w
    for r in ws.iter_rows(min_row=2):
        for c in r:
            c.alignment = Alignment(vertical="top", wrap_text=c.column_letter in "CDMNO")
    ws.freeze_panes = "B2"
    wb.create_sheet("说明").append([NOTE])
    wb.save(path)


def cmd_doctor(a) -> int:
    return zp.doctor({MODEL: ("专利状态速查", PRICE)},
                     (("requests", "requests", "调用专利服务"), ("openpyxl", "openpyxl", "生成 Excel 一览表"),
                      ("docx", "python-docx", "读 Word 里的号码")))


def cmd_check(a) -> int:
    text, src = zp.read_text(a.text, a.file) if (a.text or a.file) else ("", None)
    nums = split_numbers(text)
    if not nums:
        raise UserError("请给出公开号：--text \"CN113593194B US8046721B2\" 或 --file 号码.txt，多件用换行、空格或逗号隔开")
    if len(nums) > MAX_PATENTS:
        raise UserError(f"一次最多查 {MAX_PATENTS} 件，这次有 {len(nums)} 件，请分几次查")
    bad = [x for x in nums if not PN.fullmatch(x)]
    if bad:
        raise UserError(f"「{bad[0][:30]}」不像公开号，请写成 CN113593194B、US8046721B2 这样")
    out_dir = Path(a.out).expanduser().resolve() if a.out else (src.parent if src else Path.cwd())

    hi = PRICE * len(nums)
    print(f"共 {len(nums)} 件：{'、'.join(nums[:10])}{'……' if len(nums) > 10 else ''}")
    print(f"费用：每件约 {zhiyan_cost.money(PRICE)}，最多约 {zhiyan_cost.money(hi)}（按件计费，从 Hopkit 余额扣；"
          "没找到、号码不对的那件不扣）")
    key, _ = zp.resolve_key()
    before = zhiyan_cost.account(zp.BASE_URL, key)
    if not zhiyan_cost.check(hi, a.confirm, before):
        return 0
    if before and before["balance"] < PRICE:
        raise UserError("余额不够查一件，请先到 Hopkit 控制台充值")

    rows: list[tuple[str, dict]] = []
    for i, q in enumerate(nums):
        print(f"查第 {i + 1}/{len(nums)} 件：{q}", flush=True)
        try:
            rows.append((q, zp.call(MODEL, {"patent": q}, key, timeout=TIMEOUT)))
        except UserError as e:
            msg = str(e)
            if msg.endswith("（没有扣费）"):
                rows.append((q, {"error": msg[:-len("（没有扣费）")]}))  # 号码不对、没找到：这件不扣，接着查
                print(f"  没查到：{msg}")
                continue
            if not any("error" not in d for _, d in rows):
                raise
            # 已经查到几件（已扣费）：停下，先把查到的交出来
            print(f"  ✗ {msg}")
            rows.append((q, {"error": msg}))
            rows += [(x, {"error": "前面出错，没有查（没有扣费）"}) for x in nums[i + 1:]]
            break
    found = [d for _, d in rows if "error" not in d]
    if not found:
        raise UserError("一件都没有查到（没有扣费）：" + "；".join(f"{q} {d['error']}" for q, d in rows[:5]))

    base = zp.safe_name(a.title or (found[0].get("pn") if len(rows) == 1 else f"{len(rows)}件专利"))
    out_dir.mkdir(parents=True, exist_ok=True)
    files = [zp.unique(out_dir / f"{base}-专利状态.xlsx")]
    write_xlsx(files[0], rows)
    files.append(zp.unique(out_dir / f"{base}-专利状态.md"))
    files[1].write_text(table_md(rows), encoding="utf-8")
    files.append(zp.unique(out_dir / f"{base}-专利状态.json"))
    files[2].write_text(json.dumps([{"query": q, **d} for q, d in rows], ensure_ascii=False, indent=1), encoding="utf-8")

    count: dict[str, int] = {}
    for d in found:
        for s in (d.get("legal") or {}).get("status") or ["没有状态"]:
            count[s] = count.get(s, 0) + 1
    print(f"\n查完：共 {len(rows)} 件，查到 {len(found)} 件：" + "、".join(f"{k} {v} 件" for k, v in count.items()) + "。")
    for d in found[:10]:
        lg = d.get("legal") or {}
        ev = "、".join(lg.get("events") or [])
        flags = "，有" + "、".join(lg["flags"]) + "记录" if lg.get("flags") else ""
        print(f"  {d.get('pn')}：{'、'.join(lg.get('status') or []) or '没有状态'}{f'（{ev}）' if ev else ''}{flags}，"
              f"同族 {(d.get('family') or {}).get('count', 0)} 件")
    bad = [(q, d["error"]) for q, d in rows if "error" in d]
    if bad:
        print("没查到的：" + "；".join(f"{q}（{e}）" for q, e in bad))
    print("生成的文件：")
    for f in files:
        print(f"  {f}")
    zp.report_cost(key, PRICE)
    print(NOTE)
    return 0


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="专利状态速查（按件从 Hopkit 余额扣费）")
    sub = ap.add_subparsers(dest="cmd", required=True)
    sub.add_parser("doctor", help="检查运行环境、密钥和专利服务")
    c = sub.add_parser("check", help="查法律状态和同族，约 ¥1.8 / 件")
    c.add_argument("--text", help="公开号，多件用换行、空格或逗号隔开")
    c.add_argument("--file", help="写着公开号的文件（.txt .md .docx）")
    c.add_argument("--title", help="结果文件名用的标题，不写用公开号或件数")
    c.add_argument("--out", help="结果放哪个文件夹，默认放在文件旁边（给文字的放当前文件夹）")
    c.add_argument("--confirm", action="store_true", help="程序停下请用户确认费用时，用户同意后加上")
    a = ap.parse_args(argv)
    try:
        return {"doctor": cmd_doctor, "check": cmd_check}[a.cmd](a)
    except UserError as e:
        print(f"✗ {e}")
        return 2
    except KeyboardInterrupt:
        print("已中断。已经查过的几件可能已扣费，请到 Hopkit 控制台「使用日志」查看。")
        return 3


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    sys.exit(main())
