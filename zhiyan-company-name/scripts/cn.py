"""公司起名·店铺起名：按「地区 + 字号 + 行业 + 组织形式」出候选名称，核对禁用词、要审批的字样、字号、谐音、生僻字、多音字、撞大品牌；
出候选名单 Excel / Word。本机运行，免费，不联网；商标和重名要自己去官网查。"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import hk_route as hk
import cn_rules as R

TIPS = ("名称能不能用以登记系统为准：到当地市场监管局的「企业名称自主申报」系统输入候选名称，它会查同地区同行业有没有重名、近似。",
        "要做品牌的，先到国家知识产权局商标网（sbj.cnipa.gov.cn）查字号有没有被别人在你这类商品 / 服务上注册商标，再决定用不用。",
        "顺便查一下域名、公众号、抖音号、小红书号还能不能注册同名的。")


def show(issues):
    for lv, msg, tip in issues:
        print(f"  {lv} {msg}" + (f"：{tip}" if tip else ""))


def names_from(items):
    out = []
    for x in items:
        p = Path(x).expanduser()
        if p.suffix.lower() in (".txt", ".md", ".docx", ".csv") and p.is_file():
            for line in hk.read_text(p).splitlines():
                line = re.sub(r"^\s*(?:[-*•]|\d+[.、)）])\s*", "", line).strip().strip("|").split("|")[0].strip()
                if line and not line.startswith("#") and re.search(r"[一-鿿]", line):
                    out.append(line)
        else:
            out += [s for s in re.split(r"[,，、\s]+", x) if s]
    if not out:
        raise hk.UserError("没有要核对的名称")
    return out


def cmd_check(a):
    nbad = nall = 0
    for name in names_from(a.names):
        (reg, word, ind, form), issues = R.check(name, a.industry, a.region, a.shop)
        p = " ".join(R.mark(x) for x in R.py(word)) if word else ""
        print(f"【{name}】地区「{reg or '—'}」 字号「{word or '—'}」{f'（{p}）' if p else ''} 行业「{ind or '—'}」 组织形式「{form or '—'}」")
        if not issues:
            print("  没发现问题。")
        show(issues)
        nbad += sum(1 for x in issues if x[0] == "✘")
        nall += len(issues)
    print(f"\n{nbad} 个要改，{nall - nbad} 个提醒。")
    print("本机只查写法和忌讳，查不了重名和商标：")
    for t in TIPS:
        print(f"  · {t}")
    return 1 if nbad else 0


def cmd_pick(a):
    if a.n < 1 or a.n > 100:
        raise hk.UserError("--n 写 1～100")
    rows, style = R.pick(a.industry or "", a.like or "", a.avoid or "", a.style, a.n, a.seed, a.three, a.region, a.shop)
    if not rows:
        raise hk.UserError("没挑出合适的，换几个喜欢的字（--like）或者去掉 --avoid 试试")
    form = "" if a.shop else (a.form or "有限公司")
    print(f"候选字号（{style}风格，{len(rows)} 个）：\n")
    for i, r in enumerate(rows, 1):
        full = R.full_names(r["word"], a.region, a.industry, form) if not a.shop else [r["word"] + (a.industry or "")]
        print(f"{i:>2}. {r['word']}（{r['py']}）  {r['mean']}")
        print(f"    全称：{'  或  '.join(full)}")
        for lv, msg, tip in r["issues"]:
            print(f"    {lv} {msg}" + (f"：{tip}" if tip else ""))
    save(rows, a, form)
    print("\n这些是按字义和读音拼出来的，挑几个顺口、有意思的，再按下面的办法查重名和商标：")
    for t in TIPS:
        print(f"  · {t}")
    return 0


def save(rows, a, form):
    if a.xlsx is not None:
        from openpyxl import Workbook
        from openpyxl.styles import Alignment, Font, PatternFill
        out = hk.new_path(Path(a.xlsx or "候选名称.xlsx").expanduser().with_suffix(".xlsx"))
        wb = Workbook()
        ws = wb.active
        ws.title = "候选名称"
        head = ["序号", "字号", "拼音", "字义", "全称", "要注意", "名称自主申报", "商标查询", "域名 / 账号", "喜欢（打勾）"]
        ws.append(head)
        for c in ws[1]:
            c.font = Font(bold=True)
            c.fill = PatternFill("solid", fgColor="E8EEF4")
        for i, r in enumerate(rows, 1):
            full = R.full_names(r["word"], a.region, a.industry, form) if not a.shop else [r["word"] + (a.industry or "")]
            ws.append([i, r["word"], r["py"], r["mean"], "\n".join(full), "；".join(m for _, m, _ in r["issues"]), "", "", "", ""])
        for row in ws.iter_rows(min_row=2):
            for c in row:
                c.alignment = Alignment(wrap_text=True, vertical="center")
        for col, w in zip("ABCDEFGHIJ", (6, 10, 16, 26, 36, 24, 14, 12, 12, 12)):
            ws.column_dimensions[col].width = w
        ws.freeze_panes = "B2"
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        wb.save(out)
        print(f"\nExcel：{out}（后面几列留给你查完填结果）")
    if a.word is not None:
        from docx import Document
        from docx.oxml.ns import qn
        from docx.shared import Pt
        out = hk.new_path(Path(a.word or "候选名称.docx").expanduser().with_suffix(".docx"))
        doc = Document()
        st = doc.styles["Normal"]
        st.font.name = "Times New Roman"
        st.element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
        st.font.size = Pt(11)
        doc.add_heading("候选名称", level=1)
        t = doc.add_table(rows=1, cols=4)
        t.style = "Table Grid"
        for c, h in zip(t.rows[0].cells, ("字号", "拼音", "字义", "全称")):
            c.text = h
        for r in rows:
            full = R.full_names(r["word"], a.region, a.industry, form) if not a.shop else [r["word"] + (a.industry or "")]
            for c, v in zip(t.add_row().cells, (r["word"], r["py"], r["mean"], "\n".join(full))):
                c.text = v
        doc.add_paragraph("")
        for x in TIPS:
            doc.add_paragraph(x)
        doc.save(out)
        print(f"Word：{out}")


def cmd_full(a):
    """字号拼成全称"""
    words = names_from(a.words)
    form = "" if a.shop else (a.form or "有限公司")
    for w in words:
        full = R.full_names(w, a.region, a.industry, form) if not a.shop else [w + (a.industry or "")]
        for f in full:
            (_, word, _, _), issues = R.check(f, a.industry, a.region, a.shop)
            bad = [x for x in issues if x[0] == "✘"]
            print(f"{f}" + ("" if not bad else "  ← " + "；".join(m for _, m, _ in bad)))
    print("\n「上海××科技有限公司」和「××（上海）科技有限公司」都是常见写法，地区在中间的要满足当地规定，以登记系统为准。")
    return 0


def doctor():
    import docx
    import openpyxl
    import pypinyin
    print(f"Python {sys.version.split()[0]}，pypinyin {pypinyin.__version__}，python-docx {getattr(docx, '__version__', '?')}，openpyxl {openpyxl.__version__}")
    print("这个技能不联网、不用 Key；重名和商标要自己去官网查。")
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="cn.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("pick", help="出候选字号")
    c.add_argument("--industry", help="行业，比如 信息技术、餐饮管理、文化传媒")
    c.add_argument("--region", help="地区，比如 上海、杭州市西湖区")
    c.add_argument("--like", help="想用的字")
    c.add_argument("--avoid", help="不要的字")
    c.add_argument("--style", choices=list(R.POOL), help="风格，不写按行业选")
    c.add_argument("--form", help="组织形式，默认 有限公司")
    c.add_argument("--three", action="store_true", help="也出三个字的")
    c.add_argument("--shop", action="store_true", help="店铺名、个体户（不加有限公司）")
    c.add_argument("--n", type=int, default=20)
    c.add_argument("--seed", type=int)
    c.add_argument("--xlsx", nargs="?", const="")
    c.add_argument("--word", nargs="?", const="")
    c = s.add_parser("check", help="核对名称")
    c.add_argument("names", nargs="+", help="名称，或者一行一个名称的文件")
    c.add_argument("--industry")
    c.add_argument("--region")
    c.add_argument("--shop", action="store_true", help="店铺名、个体户")
    c = s.add_parser("full", help="字号拼成全称")
    c.add_argument("words", nargs="+")
    c.add_argument("--industry")
    c.add_argument("--region")
    c.add_argument("--form")
    c.add_argument("--shop", action="store_true")
    return hk.run(p, {"pick": cmd_pick, "check": cmd_check, "full": cmd_full}, argv)


if __name__ == "__main__":
    sys.exit(main())
