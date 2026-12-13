"""直播脚本·直播话术：按开播时间和排品单排整场流程、算每个商品讲几分钟；核对话术里的极限词、功效、价格对不上、虚假紧迫；出流程表 Excel 和话术 Word。
本机运行，免费，不联网。"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

import hk_route as hk
import ls_rules as R

SAMPLE_ITEMS = """# 排品单：一行一个商品。名称 | 到手价 | 原价(日常价) | 分钟(可空) | 类型(福利/主推/常规/返场) | 卖点
商品 | 到手价 | 原价 | 分钟 | 类型 | 卖点
加厚珊瑚绒袜子 3 双装 | 9.9 | 19.9 |  | 福利 | 冬天在家穿，三个颜色
羊毛混纺围巾 | 89 | 129 |  | 主推 | 30% 羊毛，长 180 厘米，可以当披肩
触屏保暖手套 | 39 | 59 |  | 常规 | 指尖能刷手机，和围巾一起买更划算
加绒毛线帽 | 49 | 69 |  | 常规 | 内里加绒，头围 54～60 都能戴
暖手宝充电款 | 59 | 79 |  | 主推 | 10000 毫安，可以给手机充电
"""

SAMPLE_SCRIPT = """【开场】
大家晚上好，欢迎来到直播间！今天是冬季保暖专场，八点十分开第一个福利款，珊瑚绒袜子三双只要 9.9 元，先点关注不迷路。

【羊毛混纺围巾】
天冷了出门脖子灌风的扣个 1。这条围巾是 30% 羊毛混纺，长 180 厘米，冷的时候能当披肩。我现在上手给大家看看厚度。
日常卖 129 元，今天直播间到手 89 元，七天无理由，送运费险。

【收尾】
今天的商品给大家再过一遍，没抢到的可以看看小黄车。下周三晚上八点我们讲春节送礼，记得来。
"""


def show(issues):
    for lv, msg, tip in issues:
        print(f"  {lv} {msg}" + (f"：{tip}" if tip else ""))


def load_items(f):
    p = hk.need_file(f, ".txt", ".md", ".docx", ".csv")
    return R.read_items(hk.read_text(p))


def hm(t):
    return t.strftime("%H:%M")


def cmd_plan(a):
    items = load_items(a.items)
    start = R.parse_time(a.start)
    if a.total is not None and a.total < 15:
        raise hk.UserError("--total 是整场分钟数，至少 15")
    rows, end = R.plan(items, start, a.total, a.open, a.end)
    print(f"整场 {hm(start)}～{hm(end)}，共 {sum(r['mins'] for r in rows):.0f} 分钟，{len(items)} 个商品\n")
    for r in rows:
        price = f"  {R.money(r['price'])} 元" + (f"（原价 {R.money(r['orig'])}）" if r["orig"] else "") if r["price"] is not None else ""
        print(f"{hm(r['start'])}  {r['mins']:>3.0f} 分钟  {r['part']}  {r['name']}{price}")
    issues = R.check_plan(items, rows)
    if issues:
        print("")
        show(issues)
    save(rows, items, start, end, a)
    print("\n每个商品的时间是按类型估的（福利 5 分钟、主推 12 分钟、常规 8 分钟），排品单里写了分钟的按你写的；实际播的时候看在线人数和下单情况灵活调。")
    return 1 if any(x[0] == "✘" for x in issues) else 0


def save(rows, items, start, end, a):
    if a.xlsx is not None:
        from openpyxl import Workbook
        from openpyxl.styles import Alignment, Font, PatternFill
        out = hk.new_path(Path(a.xlsx or "直播流程表.xlsx").expanduser().with_suffix(".xlsx"))
        wb = Workbook()
        ws = wb.active
        ws.title = "流程表"
        ws.append([f"直播流程表  {hm(start)}～{hm(end)}"])
        ws["A1"].font = Font(bold=True, size=14)
        ws.append(["时间", "分钟", "环节", "商品", "到手价", "原价", "讲什么", "主播", "助播 / 场控", "库存", "备注"])
        for c in ws[2]:
            c.font = Font(bold=True)
            c.fill = PatternFill("solid", fgColor="FFF1E0")
        fill = {"福利": "FDECEC", "主推": "EAF4EA"}
        for r in rows:
            ws.append([f"{hm(r['start'])}", r["mins"], r["part"], r["name"], r["price"], r["orig"], r["say"], "", "", "", ""])
            if r["kind"] in fill:
                for c in ws[ws.max_row][:4]:
                    c.fill = PatternFill("solid", fgColor=fill[r["kind"]])
        n = ws.max_row
        ws.append(["合计", f"=SUM(B3:B{n})"])
        ws[f"A{n + 1}"].font = ws[f"B{n + 1}"].font = Font(bold=True)
        for row in ws.iter_rows(min_row=3):
            for c in row:
                c.alignment = Alignment(wrap_text=True, vertical="top")
        for col, w in zip("ABCDEFGHIJK", (8, 6, 10, 22, 8, 8, 50, 10, 14, 8, 14)):
            ws.column_dimensions[col].width = w
        ws.freeze_panes = "A3"
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        wb.save(out)
        print(f"\nExcel：{out}（主播、场控、库存几列留给你们分工填）")
    if a.word is not None:
        from docx import Document
        from docx.oxml.ns import qn
        from docx.shared import Pt
        out = hk.new_path(Path(a.word or "直播话术.docx").expanduser().with_suffix(".docx"))
        doc = Document()
        st = doc.styles["Normal"]
        st.font.name = "Times New Roman"
        st.element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
        st.font.size = Pt(11)
        doc.add_heading(f"直播话术（{hm(start)}～{hm(end)}）", level=1)
        for r in rows:
            head = f"{hm(r['start'])}  {r['part']}  {r['name']}（{r['mins']:.0f} 分钟）"
            doc.add_heading(head, level=2)
            if r["price"] is not None:
                doc.add_paragraph(f"到手价 {R.money(r['price'])} 元" + (f"，原价 {R.money(r['orig'])} 元" if r["orig"] else ""))
            doc.add_paragraph(f"要点：{r['say']}")
            for x in ("话术：", "", "互动（问什么、让大家扣什么）：", ""):
                doc.add_paragraph(x)
        doc.add_paragraph("播之前：价格、库存、优惠券以后台为准；不说最、第一、全网最低，普通商品不说治病、减肥、美白。")
        doc.save(out)
        print(f"Word：{out}（每个环节留了写话术的地方）")


def cmd_check(a):
    items = load_items(a.items) if a.items else []
    nbad = nall = 0
    for f in a.files:
        p = hk.need_file(f, ".txt", ".md", ".docx")
        t = hk.read_text(p)
        issues = R.check_words(t, items)
        print(f"【{p.name}】{R.chars(t)} 字")
        if not issues:
            print("  没发现问题。")
        show(issues)
        nbad += sum(1 for x in issues if x[0] == "✘")
        nall += len(issues)
        print("")
    print(f"{nbad} 个要改，{nall - nbad} 个提醒。")
    print("本机按常见的广告法和平台规则查字面，各平台规则以平台当前的公告为准。")
    return 1 if nbad else 0


def cmd_sample(a):
    d = Path(a.out).expanduser() if a.out else Path(".")
    d.mkdir(parents=True, exist_ok=True)
    f1 = hk.new_path(d / "排品单示例.md")
    f1.write_text(SAMPLE_ITEMS, encoding="utf-8")
    f2 = hk.new_path(d / "话术示例.md")
    f2.write_text(SAMPLE_SCRIPT, encoding="utf-8")
    print(f"排品单：{f1}\n话术：{f2}")
    print("示例里的商品和价格是编的，换成你自己的。")
    return 0


def doctor():
    import docx
    import openpyxl
    print(f"Python {sys.version.split()[0]}，python-docx {getattr(docx, '__version__', '?')}，openpyxl {openpyxl.__version__}")
    print("这个技能不联网、不用 Key。")
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="ls.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("sample", help="排品单和话术示例")
    c.add_argument("--out", help="放到哪个文件夹")
    c = s.add_parser("plan", help="排整场流程")
    c.add_argument("items", help="排品单文件")
    c.add_argument("--start", default="20:00", help="开播时间，默认 20:00")
    c.add_argument("--total", type=int, help="整场多少分钟；不写按每个商品的默认时长加起来")
    c.add_argument("--open", type=int, default=5, help="开场几分钟")
    c.add_argument("--end", type=int, default=5, help="收尾几分钟")
    c.add_argument("--xlsx", nargs="?", const="")
    c.add_argument("--word", nargs="?", const="")
    c = s.add_parser("check", help="核对话术")
    c.add_argument("files", nargs="+")
    c.add_argument("--items", help="排品单，用来核对话术里报的价")
    return hk.run(p, {"sample": cmd_sample, "plan": cmd_plan, "check": cmd_check}, argv)


if __name__ == "__main__":
    sys.exit(main())
