"""学生评语：读学生表现表（Excel、csv、txt），出评语单让 AI 助手逐个写；核对字数、有没有写到这个学生的事、
有没有和别人雷同、有没有排名和伤人的话；出 Excel（方便贴进成绩系统）和 Word（剪开发给学生）。不联网、不要 Key、免费。"""
from __future__ import annotations

import argparse
import csv
import platform
import re
import sys
from pathlib import Path

import hk_route as hk

NAME_H = ("姓名", "名字", "学生", "学生姓名", "name")
SKIP_H = ("序号", "编号", "座号", "no", "")
DROP_H = ("身份证", "电话", "手机", "住址", "地址", "家庭", "父亲", "母亲", "家长", "监护人", "排名", "名次", "学号", "证件")
RANK = r"排名|名次|第[一二三四五六七八九十\d]+名|倒数第?|(全班|全年级|年级|班级|全校)(最|第[一二三四五六七八九十\d]+)|前[三五十]名|后[三五十]名"
TEMPLATE = ["姓名", "成绩情况", "优点", "要改进的", "特长爱好", "班级职务", "这学期的事", "备注"]
GRADES = ("小学低年级", "小学", "初中", "高中", "中职", "大学")
KINDS = ("期末", "操行", "毕业", "学期中", "家长会")
BAD = [
    (RANK, "排名、比较名次"),
    (r"智商|笨|蠢|脑子不|差生|坏学生|没出息|没救|朽木|废物|拖后腿|害群之马", "伤人的说法"),
    (r"单亲|离异|留守|低保|贫困|家境|家庭条件|父母离|没有爸|没有妈", "家庭情况（隐私）"),
    (r"多动症|抑郁|自闭|焦虑症|智力|发育迟|心理疾病|心理问题", "健康、心理诊断（隐私）"),
    (r"比[^，。]{0,6}(同学|别人)(都)?(好|强|差|快|慢)", "和别的同学比"),
]
SEP = re.compile(r"[，,、；;。\n/|]+")


def norm(h):
    return re.sub(r"[\s_：:（）()]", "", str(h or "").strip().lower())


def read_rows(f):
    suf = f.suffix.lower()
    if suf in (".xlsx", ".xlsm"):
        from openpyxl import load_workbook
        wb = load_workbook(f, read_only=True, data_only=True)
        rows = [["" if c is None else str(c).strip() for c in r] for r in wb.worksheets[0].iter_rows(values_only=True)]
        wb.close()
    elif suf == ".csv":
        rows = [[c.strip() for c in r] for r in csv.reader(hk.read_text(f).splitlines())]
    elif suf in (".txt", ".md", ".docx"):
        text = hk.read_text(f)
        if text.lstrip().startswith("|"):
            rows = [[c.strip() for c in ln.strip().strip("|").split("|")] for ln in text.splitlines()
                    if ln.strip().startswith("|") and not re.fullmatch(r"[\s|:\-]+", ln)]
        else:
            rows = [["姓名", "表现"]]
            for ln in text.splitlines():
                m = re.match(r"\s*(?:\d+[.、．)\s]+)?([^\s：:\t，,]{2,5})\s*[：:\t，,]\s*(.+)", ln)
                if m:
                    rows.append([m.group(1), m.group(2).strip()])
    elif suf == ".xls":
        raise hk.UserError("老的 .xls 读不了，请在 Excel 里另存为 .xlsx 再传")
    else:
        raise hk.UserError(f"{f.name} 不是 Excel、csv 或 txt 文件")
    rows = [r for r in rows if any(c for c in r)]
    if len(rows) < 2:
        raise hk.UserError("表里没有学生（第一行是表头，下面每行一个学生；txt 写成「张三：表现……」一行一个）")
    return rows


def load(f):
    rows = read_rows(f)
    head = rows[0]
    ni = next((i for i, h in enumerate(head) if norm(h) in NAME_H), None)
    if ni is None:
        raise hk.UserError("表头里没有「姓名」这一列")
    keep, dropped = [], []
    for i, h in enumerate(head):
        if i == ni or norm(h) in SKIP_H:
            continue
        (dropped if any(k in str(h) for k in DROP_H) else keep).append(i)
    out, seen = [], set()
    for r in rows[1:]:
        r = list(r) + [""] * (len(head) - len(r))
        name = r[ni].strip()
        if not name:
            continue
        if name in seen:
            raise hk.UserError(f"有两个「{name}」，请在表里区分一下（比如 张伟A、张伟B）")
        seen.add(name)
        facts = [(str(head[i]).strip(), r[i].strip()) for i in keep if r[i].strip()]
        kws = []
        for _, v in facts:
            for x in SEP.split(re.sub(RANK, "", v)):
                x = x.strip(" ：:")
                if 2 <= len(x) <= 14 and not re.fullmatch(r"[\d.\s%分]+", x) and x not in kws:
                    kws.append(x)
        out.append({"name": name, "facts": facts, "kws": kws})
    if not out:
        raise hk.UserError("表里没有学生")
    return out, [str(head[i]) for i in dropped]


def cmd_template(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    wb = Workbook()
    ws = wb.active
    ws.title = "学生"
    ws.append(TEMPLATE)
    ws.append(["王小明", "语文优，数学良，英语进步明显", "乐于助人，字写得工整", "上课有时走神，作业偶尔拖", "画画、足球", "图书角管理员", "运动会 400 米第三", ""])
    for c in ws[1]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="E8F0EA")
    for col, w in zip("ABCDEFGH", (10, 24, 24, 24, 14, 14, 24, 14)):
        ws.column_dimensions[col].width = w
    n = wb.create_sheet("说明")
    for t in ("一行一个学生，第二行是例子，用的时候删掉。",
              "写具体的事比写形容词好：「运动会 400 米第三」「帮同桌补了两周数学」比「积极向上」更能写出不一样的评语。",
              "列可以增删、改名，只要有「姓名」这一列。",
              "不要填身份证号、电话、住址、家庭情况、排名，这些不该出现在评语里（填了也会被跳过）。"):
        n.append([t])
    n.column_dimensions["A"].width = 100
    for row in n.iter_rows():
        row[0].alignment = Alignment(wrap_text=True)
    out = Path(a.out).expanduser() if a.out else Path.cwd()
    f = hk.new_path(out / "学生表现表.xlsx")
    wb.save(f)
    print(f"写好了：{f}\n一行一个学生，写具体的事，写好后用 sheet 出评语单。")
    return 0


def parse_len(s):
    m = re.fullmatch(r"\s*(\d+)\s*(?:[-～~—到]\s*(\d+))?\s*", s or "")
    if not m:
        raise hk.UserError("--len 写 80-120 这样")
    lo = int(m.group(1))
    hi = int(m.group(2) or lo + 40)
    if not 20 <= lo <= hi <= 600:
        raise hk.UserError("--len 要在 20～600 字之间")
    return lo, hi


def cmd_sheet(a):
    f = hk.need_file(a.file)
    stu, dropped = load(f)
    lo, hi = parse_len(a.len)
    out = Path(a.out).expanduser() if a.out else f.parent
    g = hk.new_path(out / f"{f.stem}_评语单.md")
    lines = [f"# {a.kind}评语单", "",
             f"要求：{a.grade}；{a.kind}评语；{'第二人称（你）' if a.person == 2 else '第三人称（该生 / 他 / 她）'}；每条 {lo}～{hi} 字",
             "", "写法：每人先写一两件这学期的具体的事（从「表现」里挑），再说优点，要改进的用「希望」「如果」这类说法，结尾给一句鼓励。"
             "不排名、不和别的同学比、不提家庭和健康。只改「评语：」后面的【待填】，别的不要动。", ""]
    for i, s in enumerate(stu, 1):
        lines += [f"## {i}. {s['name']}", "表现：" + ("；".join(v if k == "表现" else f"{k}：{v}" for k, v in s["facts"]) or "（表里没写）"),
                  "关键词：" + ("、".join(s["kws"]) or "（无）"), "评语：【待填】", ""]
    g.write_text("\n".join(lines), encoding="utf-8")
    print(f"共 {len(stu)} 个学生，评语单：{g}")
    if dropped:
        print(f"⚠ 跳过了这几列（隐私或排名，不该写进评语）：{'、'.join(dropped)}")
    thin = [s["name"] for s in stu if len(s["kws"]) < 2]
    if thin:
        print(f"⚠ 这几个学生表里写得太少，评语容易写成套话，最好请老师补一两件具体的事：{'、'.join(thin[:20])}"
              + ("……" if len(thin) > 20 else ""))
    print("下一步：逐个把【待填】换成评语，再跑 verify。")
    return 0


def parse_sheet(f):
    text = hk.read_text(f)
    m = re.search(r"要求：([^；\n]+)；([^；\n]+)；([^；\n]+)；每条 (\d+)～(\d+) 字", text)
    if not m:
        raise hk.UserError("这不是 sheet 出的评语单（开头的「要求：」那行被改了）")
    meta = dict(grade=m.group(1), kind=m.group(2).replace("评语", ""), person=2 if "第二人称" in m.group(3) else 3,
                lo=int(m.group(4)), hi=int(m.group(5)))
    stu = []
    for blk in re.split(r"\n(?=## \d+\. )", text)[1:]:
        h = re.match(r"## (\d+)\. (.+)", blk)
        kw = re.search(r"\n关键词：(.*)", blk)
        cm = re.search(r"\n评语：(.*)", blk, re.S)
        if not h or not cm:
            raise hk.UserError(f"评语单格式被改了：{blk[:30]}……")
        kws = [] if not kw or kw.group(1).strip() == "（无）" else [x for x in kw.group(1).split("、") if x]
        stu.append({"no": int(h.group(1)), "name": h.group(2).strip(), "kws": kws, "c": cm.group(1).strip()})
    if not stu:
        raise hk.UserError("评语单里没有学生")
    return meta, stu


def clen(t):
    return len(re.sub(r"\s", "", t))


def grams(t, n=3):
    t = re.sub(r"[\s，。、；：！？“”‘’（）,.!?;:\"'()]", "", t)
    return {t[i:i + n] for i in range(len(t) - n + 1)}


def hit(kw, c):
    if kw in c:
        return True
    core = re.sub(r"[的了很比较非常特别有时偶尔经常总是]", "", kw)
    if len(core) >= 2 and core in c:
        return True
    bi = [core[i:i + 2] for i in range(len(core) - 1)]
    return len(bi) >= 2 and sum(b in c for b in bi) >= max(2, len(bi) * 2 // 3)


def check(meta, stu):
    """返回 (要改, 提醒)，每条是 (序号, 姓名, 说明)"""
    bad, warn = [], []
    names = [s["name"] for s in stu]
    for s in stu:
        c, n = s["c"], s["name"]
        if "【待填】" in c or not c:
            bad.append((s["no"], n, "还没写"))
            continue
        L = clen(c)
        if L < meta["lo"]:
            bad.append((s["no"], n, f"{L} 字，少于 {meta['lo']} 字"))
        elif L > meta["hi"]:
            bad.append((s["no"], n, f"{L} 字，多于 {meta['hi']} 字"))
        for pat, why in BAD:
            mm = re.search(pat, c)
            if mm:
                bad.append((s["no"], n, f"有{why}：「{mm.group(0)}」"))
        others = [o for o in names if o != n and len(o) >= 2 and o in c and o not in n]
        if others:
            bad.append((s["no"], n, f"写到了别的学生：{'、'.join(others)}"))
        if meta["person"] == 2 and re.search(r"该生|该同学", c):
            bad.append((s["no"], n, "要求第二人称（你），里面写了「该生」"))
        if meta["person"] == 3 and re.match(r"\s*你", c):
            warn.append((s["no"], n, "要求第三人称，开头用了「你」"))
        if not s["kws"]:
            warn.append((s["no"], n, "表里没写这个学生的事，评语容易是套话，请老师补一件具体的事或亲自看一眼"))
        else:
            h = [k for k in s["kws"] if hit(k, c)]
            if not h:
                bad.append((s["no"], n, "没写到表里这个学生的任何一件事，像套话"))
            elif len(h) < 2 and len(s["kws"]) >= 3:
                warn.append((s["no"], n, f"只写到「{h[0]}」一件事，可以再具体一点"))
        if not re.search(r"希望|期待|期望|相信|祝|加油|如果|继续|争取|愿你|盼", c):
            warn.append((s["no"], n, "结尾没有鼓励或期望"))
    done = [s for s in stu if s["c"] and "【待填】" not in s["c"]]
    G = {s["no"]: grams(re.sub("|".join(map(re.escape, names)), "", s["c"])) for s in done}
    for i, x in enumerate(done):
        for y in done[i + 1:]:
            A, B = G[x["no"]], G[y["no"]]
            if not A or not B:
                continue
            j = len(A & B) / len(A | B)
            if j >= 0.45:
                bad.append((y["no"], y["name"], f"和 {x['name']} 的评语太像（重合 {j:.0%}），换个写法"))
            elif j >= 0.3:
                warn.append((y["no"], y["name"], f"和 {x['name']} 的评语有点像（重合 {j:.0%}）"))
    if len(done) >= 6:
        from collections import Counter
        heads = Counter(re.sub(r"\s", "", s["c"])[:4] for s in done)
        for h, k in heads.most_common(3):
            if k >= max(3, len(done) // 4):
                warn.append((0, "全班", f"有 {k} 条都用「{h}」开头，开头换换花样"))
    return bad, warn


def cmd_verify(a):
    f = hk.need_file(a.file, ".md", ".txt")
    meta, stu = parse_sheet(f)
    bad, warn = check(meta, stu)
    done = sum(1 for s in stu if s["c"] and "【待填】" not in s["c"])
    print(f"{len(stu)} 个学生，写好 {done} 个；要求 {meta['lo']}～{meta['hi']} 字")
    for no, n, why in sorted(bad):
        print(f"  ✘ {no}. {n}：{why}")
    for no, n, why in sorted(warn):
        print(f"  ⚠ {'' if no == 0 else f'{no}. '}{n}：{why}")
    if bad:
        print(f"\n要改 {len(bad)} 处，改完再跑 verify。")
        return 1
    print("\n✔ 核对通过" + ("（⚠ 的是建议，可以改也可以不改）" if warn else "") + "。下一步：out 出 Excel 和 Word。")
    return 0


def cmd_out(a):
    f = hk.need_file(a.file, ".md", ".txt")
    meta, stu = parse_sheet(f)
    bad, _ = check(meta, stu)
    if bad:
        raise hk.UserError(f"还有 {len(bad)} 处要改，先跑 verify 改好")
    from docx import Document
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font
    out = Path(a.out).expanduser() if a.out else f.parent
    stem = re.sub(r"_评语单(_\d+)?$", "", f.stem)
    wb = Workbook()
    ws = wb.active
    ws.title = "评语"
    ws.append(["序号", "姓名", "评语", "字数"])
    for s in stu:
        ws.append([s["no"], s["name"], s["c"], clen(s["c"])])
    for c in ws[1]:
        c.font = Font(bold=True)
    ws.column_dimensions["A"].width, ws.column_dimensions["B"].width = 6, 10
    ws.column_dimensions["C"].width, ws.column_dimensions["D"].width = 90, 6
    for row in ws.iter_rows(min_row=2):
        row[2].alignment = Alignment(wrap_text=True, vertical="top")
    fx = hk.new_path(out / f"{stem}_评语.xlsx")
    wb.save(fx)

    d = Document()
    sec = d.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    sec.left_margin = sec.right_margin = Cm(1.8)
    sec.top_margin = sec.bottom_margin = Cm(1.5)
    st = d.styles["Normal"]
    st.font.name = "宋体"
    st.font.size = Pt(a.size)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    title = a.title or f"{meta['kind']}评语"
    for s in stu:
        t = d.add_table(rows=1, cols=1)
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        cell = t.rows[0].cells[0]
        cell.width = Cm(17.4)
        tcPr = cell._tc.get_or_add_tcPr()
        borders = OxmlElement("w:tcBorders")
        for side in ("top", "left", "bottom", "right"):
            e = OxmlElement(f"w:{side}")
            e.set(qn("w:val"), "dashed")
            e.set(qn("w:sz"), "6")
            e.set(qn("w:color"), "999999")
            borders.append(e)
        tcPr.append(borders)
        p = cell.paragraphs[0]
        r = p.add_run(f"{s['name']}  {title}")
        r.bold = True
        p2 = cell.add_paragraph()
        p2.paragraph_format.first_line_indent = Pt(a.size * 2)
        p2.paragraph_format.line_spacing = 1.35
        p2.add_run(s["c"])
        if a.sign:
            p3 = cell.add_paragraph()
            p3.alignment = 2
            p3.add_run(a.sign)
        d.add_paragraph().paragraph_format.space_after = Pt(2)
    fd = hk.new_path(out / f"{stem}_评语.docx")
    d.save(fd)
    print(f"写好了：\n  {fx}（一列姓名一列评语，可以复制到成绩系统）\n  {fd}（每人一格，沿虚线剪开）")
    return 0


def doctor():
    print(f"Python {platform.python_version()}（{platform.system()}）")
    import docx  # noqa: F401
    import openpyxl  # noqa: F401
    print("Word、Excel 组件：有")
    print("这个技能不联网、不用 Key，学生表不上传。")
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="comment.py")
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("template", help="生成学生表现表模板")
    c.add_argument("--out")
    c = s.add_parser("sheet", help="读学生表，出评语单")
    c.add_argument("file")
    c.add_argument("--grade", default="小学", choices=GRADES)
    c.add_argument("--kind", default="期末", choices=KINDS)
    c.add_argument("--person", type=int, default=2, choices=(2, 3))
    c.add_argument("--len", default="80-120")
    c.add_argument("--out")
    c = s.add_parser("verify", help="核对评语单")
    c.add_argument("file")
    c = s.add_parser("out", help="出 Excel 和 Word")
    c.add_argument("file")
    c.add_argument("--title")
    c.add_argument("--sign", default="")
    c.add_argument("--size", type=float, default=12)
    c.add_argument("--out")
    return hk.run(p, {"template": cmd_template, "sheet": cmd_sheet, "verify": cmd_verify, "out": cmd_out}, argv)


if __name__ == "__main__":
    sys.exit(main())
