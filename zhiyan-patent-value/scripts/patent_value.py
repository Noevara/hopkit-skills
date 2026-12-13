"""专利价值评估：给公开号，逐件查参考估值（美元）和法律、技术、市场、经济、战略 5 个维度评分，出 Excel 和 md 一览表。

  doctor              检查运行环境、Hopkit 密钥和专利服务（只查询，不扣费）
  check               评一批专利。每件约 ¥1.8，没找到、没有估值（已失效、外观设计等）的那件不扣；一次最多 20 件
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

zp.UA = "zhiyan-patent-value/1.0"
MODEL = "patent-value"
PRICE = 1.8
MAX_PATENTS = 20
TIMEOUT = 90
SPLIT = re.compile(r"[\s,，;；、]+")
SKIP = re.compile(r"^(公开号|公告号|专利号|pn)[:：]?$", re.I)
PN = re.compile(r"[A-Za-z]{2}[A-Za-z0-9.\-]{3,30}")
DIMS = (("legal", "法律"), ("technology", "技术"), ("market", "市场"), ("economy", "经济"), ("strategy", "战略"))
TYPES = {"PATENT": "发明授权", "APPLICATION": "发明申请", "UTILITY": "实用新型", "DESIGN": "外观设计"}
NOTE = ("估值是专利数据库按引用、同族、权利要求、法律状态、技术领域增长等指标用模型算出来的参考值（美元，每季度更新），"
        "不是评估报告，也不是成交价；5 个维度是 0～100 的评分，越高越好。转让、许可、质押、出资入股等要定价的，"
        "请找有资质的资产评估机构出具评估报告。只给审中和有效的发明、实用新型估值，已失效的、外观设计、PCT 国际申请没有。")
COLS = ("你填的号码", "公开号", "标题", "申请人", "公开日", "类型", "估值（美元）",
        "法律评分", "技术评分", "市场评分", "经济评分", "战略评分", "说明")


def split_numbers(text: str) -> list[str]:
    seen, out = set(), []
    for x in SPLIT.split(text or ""):
        x = x.strip()
        if x and not SKIP.match(x) and x.upper() not in seen:
            seen.add(x.upper())
            out.append(x)
    return out


def usd(n) -> str:
    return f"${n:,}" if isinstance(n, int) else "—"


def row(q: str, d: dict) -> list:
    if "error" in d:
        return [q] + [""] * 11 + [d["error"]]
    v = d.get("value") or {}
    sc = v.get("scores") or {}
    note = "同号的其他文本：" + "、".join(d["others"]) if d.get("others") else ""
    return [q, d.get("pn", ""), d.get("title", ""), "、".join(d.get("applicants") or []), d.get("pub_date", ""),
            TYPES.get(d.get("type", ""), d.get("type", "")), v.get("usd")] + [sc.get(k) for k, _ in DIMS] + [note]


def scores(d: dict) -> str:
    sc = (d.get("value") or {}).get("scores") or {}
    return "、".join(f"{n} {sc[k]}" for k, n in DIMS if sc.get(k) is not None)


def table_md(rows: list[tuple[str, dict]]) -> str:
    ok = [d for _, d in rows if "error" not in d]
    lines = ["# 专利价值评估", "", f"查询日期 {date.today().isoformat()}，共 {len(rows)} 件，有估值的 {len(ok)} 件。", "",
             "| 序号 | 公开号 | 标题 | 申请人 | 估值（美元） | 法律 | 技术 | 市场 | 经济 | 战略 |",
             "|---|---|---|---|---|---|---|---|---|---|"]
    for i, (q, d) in enumerate(rows, 1):
        if "error" in d:
            lines.append(f"| {i} | {cell(q)} | {cell(d['error'])} | — | — | — | — | — | — | — |")
            continue
        v = d.get("value") or {}
        sc = v.get("scores") or {}
        lines.append(f"| {i} | {cell(d.get('pn'))} | {cell(d.get('title')) or '—'} | "
                     f"{cell('、'.join(d.get('applicants') or [])) or '—'} | {usd(v.get('usd'))} | "
                     + " | ".join("—" if sc.get(k) is None else str(sc[k]) for k, _ in DIMS) + " |")
    lines += ["", "---", "", NOTE, ""]
    return "\n".join(lines)


def write_xlsx(path: Path, rows: list[tuple[str, dict]]) -> None:
    import openpyxl
    from openpyxl.styles import Alignment, Font

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "专利价值"
    ws.append(COLS)
    for c in ws[1]:
        c.font = Font(bold=True)
    for q, d in rows:
        ws.append(row(q, d))
    for col, w in zip("ABCDEFGHIJKLM", (16, 16, 36, 24, 12, 10, 14, 8, 8, 8, 8, 8, 36)):
        ws.column_dimensions[col].width = w
    for r in ws.iter_rows(min_row=2):
        for c in r:
            c.alignment = Alignment(vertical="top", wrap_text=c.column_letter in "CDM")
            if c.column_letter == "G":
                c.number_format = "#,##0"
    ws.freeze_panes = "B2"
    wb.create_sheet("说明").append([NOTE])
    wb.save(path)


def cmd_doctor(a) -> int:
    return zp.doctor({MODEL: ("专利价值评估", PRICE)},
                     (("requests", "requests", "调用专利服务"), ("openpyxl", "openpyxl", "生成 Excel 一览表"),
                      ("docx", "python-docx", "读 Word 里的号码")))


def cmd_check(a) -> int:
    text, src = zp.read_text(a.text, a.file) if (a.text or a.file) else ("", None)
    nums = split_numbers(text)
    if not nums:
        raise UserError("请给出公开号：--text \"CN114824537B US10000000B2\" 或 --file 号码.txt，多件用换行、空格或逗号隔开")
    if len(nums) > MAX_PATENTS:
        raise UserError(f"一次最多评 {MAX_PATENTS} 件，这次有 {len(nums)} 件，请分几次")
    bad = [x for x in nums if not PN.fullmatch(x)]
    if bad:
        raise UserError(f"「{bad[0][:30]}」不像公开号，请写成 CN114824537B、US10000000B2 这样")
    out_dir = Path(a.out).expanduser().resolve() if a.out else (src.parent if src else Path.cwd())

    hi = PRICE * len(nums)
    print(f"共 {len(nums)} 件：{'、'.join(nums[:10])}{'……' if len(nums) > 10 else ''}")
    print(f"费用：每件约 {zhiyan_cost.money(PRICE)}，最多约 {zhiyan_cost.money(hi)}（按件计费，从 Hopkit 余额扣；"
          "没找到、没有估值的那件不扣）")
    key, _ = zp.resolve_key()
    before = zhiyan_cost.account(zp.BASE_URL, key)
    if not zhiyan_cost.check(hi, a.confirm, before):
        return 0
    if before and before["balance"] < PRICE:
        raise UserError("余额不够评一件，请先到 Hopkit 控制台充值")

    rows: list[tuple[str, dict]] = []
    for i, q in enumerate(nums):
        print(f"查第 {i + 1}/{len(nums)} 件：{q}", flush=True)
        try:
            rows.append((q, zp.call(MODEL, {"patent": q}, key, timeout=TIMEOUT)))
        except UserError as e:
            msg = str(e)
            if msg.endswith("（没有扣费）"):
                rows.append((q, {"error": msg[:-len("（没有扣费）")]}))  # 没找到、没有估值：这件不扣，接着查
                print(f"  没有估值：{msg}")
                continue
            if not any("error" not in d for _, d in rows):
                raise
            # 已经评到几件（已扣费）：停下，先把评到的交出来
            print(f"  ✗ {msg}")
            rows.append((q, {"error": msg}))
            rows += [(x, {"error": "前面出错，没有查（没有扣费）"}) for x in nums[i + 1:]]
            break
    found = [d for _, d in rows if "error" not in d]
    if not found:
        raise UserError("一件都没有估值（没有扣费）：" + "；".join(f"{q} {d['error']}" for q, d in rows[:5]))

    base = zp.safe_name(a.title or (found[0].get("pn") if len(rows) == 1 else f"{len(rows)}件专利"))
    out_dir.mkdir(parents=True, exist_ok=True)
    files = [zp.unique(out_dir / f"{base}-专利价值.xlsx")]
    write_xlsx(files[0], rows)
    files.append(zp.unique(out_dir / f"{base}-专利价值.md"))
    files[1].write_text(table_md(rows), encoding="utf-8")
    files.append(zp.unique(out_dir / f"{base}-专利价值.json"))
    files[2].write_text(json.dumps([{"query": q, **d} for q, d in rows], ensure_ascii=False, indent=1), encoding="utf-8")

    print(f"\n评完：共 {len(rows)} 件，有估值的 {len(found)} 件。")
    for d in found[:10]:
        print(f"  {d.get('pn')}：估值约 {usd((d.get('value') or {}).get('usd'))}；评分 {scores(d)}")
    bad = [(q, d["error"]) for q, d in rows if "error" in d]
    if bad:
        print("没有估值的：" + "；".join(f"{q}（{e}）" for q, e in bad))
    print("生成的文件：")
    for f in files:
        print(f"  {f}")
    zp.report_cost(key, PRICE)
    print(NOTE)
    return 0


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="专利价值评估（按件从 Hopkit 余额扣费）")
    sub = ap.add_subparsers(dest="cmd", required=True)
    sub.add_parser("doctor", help="检查运行环境、密钥和专利服务")
    c = sub.add_parser("check", help="查参考估值和 5 个维度评分，约 ¥1.8 / 件")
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
        print("已中断。已经评过的几件可能已扣费，请到 Hopkit 控制台「使用日志」查看。")
        return 3


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    sys.exit(main())
