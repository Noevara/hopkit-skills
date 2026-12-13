"""中期报告、结题报告：项目进展表（考核指标、成果、经费、进度）汇总成表格和统计，出提纲，
核对报告里的数字和进展表对不对得上，出 Word。不联网、不要 Key、免费。"""
from __future__ import annotations

import argparse
import datetime as dt
import platform
import re
import sys
from collections import Counter, OrderedDict
from pathlib import Path

import hk_route as hk

SHEETS = OrderedDict([
    ("考核指标", ["序号", "指标（照任务书原文）", "计划值", "完成值", "单位", "佐证材料"]),
    ("成果", ["类型", "名称", "作者或完成人", "刊物、授权号或颁奖单位", "时间", "状态", "标注本项目"]),
    ("经费", ["科目", "预算（万元）", "已支出（万元）", "说明"]),
    ("进度", ["计划内容", "计划完成时间", "实际情况", "说明"]),
])
EXAMPLE = {
    "考核指标": [[1, "发表高水平论文", 4, 3, "篇", "见成果表"], [2, "申请发明专利", 2, 2, "项", "受理通知书"],
                [3, "培养研究生", 3, 2, "人", ""]],
    "成果": [["论文", "示例论文题目", "张三，李四", "某某学报", "2026-05", "已发表", "是"],
            ["专利", "一种示例方法", "张三", "CN2026xxxxxxx.x", "2026-03", "已受理", "是"]],
    "经费": [["设备费", 10, 8.5, ""], ["材料费", 6, 3.2, ""], ["测试化验加工费", 4, 1.0, ""], ["差旅费/会议费", 3, 1.8, ""],
            ["劳务费", 5, 2.5, ""], ["出版/文献/知识产权事务费", 2, 0.6, ""]],
    "进度": [["完成文献调研和方案设计", "2025-12", "已完成", ""], ["搭建实验平台", "2026-06", "进行中", "设备到货推迟两个月"],
            ["完成第一阶段实验", "2026-12", "未开始", ""]],
}
DONE_ST = ("已发表", "已出版", "已授权", "已登记", "已获奖", "已完成", "已采纳", "已验收", "见刊", "已鉴定")
PEND_ST = ("已录用", "已接收", "在线发表", "已受理", "实审", "公开", "在审", "审稿", "投稿", "撰写")
VAGUE = ["取得了一定成果", "取得了一定进展", "取得了阶段性成果", "进展顺利", "基本完成", "圆满完成", "达到了预期", "达到预期目标",
         "国内领先", "国际领先", "国际先进", "填补了空白", "填补国内空白", "具有重要意义", "意义重大", "显著提高", "大幅提升",
         "广泛应用", "得到了广泛", "效果良好", "效果显著", "反响良好"]
OUTLINE = {
    "中期": ["一、项目基本情况（名称、编号、负责人、起止时间、经费）",
             "二、研究工作进展（按任务书的研究内容逐项写：计划做什么、实际做了什么、完成到哪一步）",
             "三、考核指标完成情况（用进展汇总里的表；没完成的写原因）",
             "四、阶段性成果（论文、专利、软著、获奖、人才培养；在审的单列，不算完成）",
             "五、经费使用情况（预算、已支出、执行率；执行率偏低或某科目超支的说明原因）",
             "六、存在的问题和调整（研究内容、进度、人员、经费有没有调整，是否报批）",
             "七、下一阶段工作计划（对照剩下的指标，写到季度或月）"],
    "结题": ["一、项目基本情况（名称、编号、负责人、起止时间、经费、参与人员）",
             "二、研究工作总结（按任务书的研究内容逐项写：做了什么、怎么做的、得到什么结果）",
             "三、考核指标完成情况（逐条对照任务书：计划值、完成值、佐证材料；未完成的写清原因）",
             "四、主要成果（论文、专利、软著、标准、获奖、人才培养；只列标注本项目的）",
             "五、成果的创新点和应用情况（有证明材料的才写应用、转化、经济效益）",
             "六、经费使用情况（预算、决算、执行率，调整过的科目和审批情况）",
             "七、存在的问题和后续研究设想",
             "附件：成果清单、佐证材料目录"],
}


def num(v):
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "")
    m = re.fullmatch(r"-?\d+(\.\d+)?", s)
    return float(s) if m else None


def fmt(x):
    if x is None:
        return "—"
    return f"{x:g}" if abs(x - round(x)) < 1e-9 else f"{x:.2f}".rstrip("0").rstrip(".")


def read_book(f):
    from openpyxl import load_workbook
    if f.suffix.lower() == ".xls":
        raise hk.UserError("老的 .xls 读不了，请在 Excel 里另存为 .xlsx 再传")
    if f.suffix.lower() not in (".xlsx", ".xlsm"):
        raise hk.UserError(f"{f.name} 不是 Excel（.xlsx）文件；先用 template 生成进展表")
    wb = load_workbook(f, read_only=True, data_only=True)
    data = {}
    for ws in wb.worksheets:
        name = next((k for k in SHEETS if k in ws.title), None)
        if not name:
            continue
        rows = [["" if c is None else c for c in r] for r in ws.iter_rows(values_only=True)]
        rows = [r for r in rows if any(str(c).strip() for c in r)]
        data[name] = rows[1:] if rows else []
    wb.close()
    if not data:
        raise hk.UserError("表里没有「考核指标」「成果」「经费」「进度」这几页（用 template 生成的表来填）")
    return data


def md_table(head, rows):
    out = ["| " + " | ".join(head) + " |", "|" + "---|" * len(head)]
    for r in rows:
        out.append("| " + " | ".join(str(c).replace("|", "/").replace("\n", " ") for c in r) + " |")
    return out


def tally(data, kind, start=None, end=None, today=None):
    """返回 (md 行, 提醒, 数字集合, 只作为计划值出现的数字)"""
    lines, warn, nums, plans = [], [], set(), set()
    today = today or dt.date.today()

    def keep(cat, *xs):
        for x in xs:
            if x is not None:
                nums.add((cat, round(float(x), 2)))

    ind = data.get("考核指标", [])
    if ind:
        lines += ["## 考核指标完成情况", ""]
        rows, short = [], 0
        for r in ind:
            r = list(r) + [""] * 6
            name = str(r[1]).strip()
            if not name:
                continue
            plan, done, unit = num(r[2]), num(r[3]), str(r[4]).strip()
            rate = done / plan if plan and done is not None else None
            if rate is not None:
                keep("n", done)
                keep("%", rate * 100)
                plans.add(("n", round(plan, 2)))
            st = "—" if rate is None else ("已完成" if rate >= 1 else "未完成")
            if rate is not None and rate < 1:
                short += 1
                warn.append(f"指标「{name}」完成 {fmt(done)}/{fmt(plan)}{unit}，{'结题时要写清原因' if kind == '结题' else '下一阶段计划要写怎么补上'}")
            if rate is None and str(r[2]).strip():
                warn.append(f"指标「{name}」的计划值或完成值不是数字（{r[2]} / {r[3]}），要手写完成情况")
            rows.append([fmt(num(r[0])) if num(r[0]) is not None else r[0], name,
                         f"{r[2]}{unit}" if r[2] != "" else "—", f"{r[3]}{unit}" if r[3] != "" else "—",
                         f"{rate:.0%}" if rate is not None else "—", st, r[5]])
        lines += md_table(["序号", "指标", "计划", "完成", "完成率", "情况", "佐证"], rows)
        n_ok = sum(1 for x in rows if x[5] == "已完成")
        keep("n", len(rows), n_ok)
        lines += ["", f"共 {len(rows)} 项指标，已完成 {n_ok} 项" + (f"，未完成 {short} 项" if short else "") + "。", ""]

    res = data.get("成果", [])
    if res:
        lines += ["## 成果统计", ""]
        cnt_done, cnt_pend, cnt_other, rows = Counter(), Counter(), Counter(), []
        unmarked = []
        for r in res:
            r = list(r) + [""] * 7
            typ, name, st, mark = str(r[0]).strip() or "其他", str(r[1]).strip(), str(r[5]).strip(), str(r[6]).strip()
            if not name:
                continue
            if mark in ("否", "没有", "未标注", "无"):
                unmarked.append(name)
            if any(k in st for k in DONE_ST):
                cnt_done[typ] += 1
                grp = "已完成"
            elif any(k in st for k in PEND_ST):
                cnt_pend[typ] += 1
                grp = "在审 / 受理中"
            else:
                cnt_other[typ] += 1
                grp = "状态没写清"
            rows.append([typ, name, r[2], r[3], r[4], st or "—", grp])
        types = list(dict.fromkeys([x[0] for x in rows]))
        trows = [[t, cnt_done[t], cnt_pend[t], cnt_other[t]] for t in types]
        for t in types:
            keep("n", cnt_done[t], cnt_pend[t], cnt_done[t] + cnt_pend[t])
        lines += md_table(["类型", "已完成（发表、授权、登记）", "在审、受理中", "状态没写清"], trows)
        lines += ["", "成果清单：", ""] + md_table(["类型", "名称", "作者", "刊物或编号", "时间", "状态", "归类"], rows) + [""]
        if sum(cnt_pend.values()):
            warn.append(f"有 {sum(cnt_pend.values())} 项成果还在审或只是受理，报告里要单列，不能写成已发表、已授权")
        if sum(cnt_other.values()):
            warn.append(f"有 {sum(cnt_other.values())} 项成果的状态没写清（写「已发表」「已授权」「已受理」这类）")
        if unmarked:
            warn.append(f"这几项没标注本项目，一般不能算本项目成果：{'、'.join(unmarked[:5])}")

    fee = data.get("经费", [])
    if fee:
        lines += ["## 经费使用情况", ""]
        rows, tb, ts = [], 0.0, 0.0
        for r in fee:
            r = list(r) + [""] * 4
            name = str(r[0]).strip()
            if not name or name in ("合计", "总计"):
                continue
            b, s = num(r[1]), num(r[2])
            if b is None and s is None:
                continue
            b, s = b or 0.0, s or 0.0
            tb, ts = tb + b, ts + s
            rate = s / b if b else None
            keep("w", b, s, round(b - s, 2))
            keep("%", round(rate * 100, 1) if rate is not None else None)
            rows.append([name, fmt(b), fmt(s), f"{rate:.1%}" if rate is not None else "—", fmt(round(b - s, 4)), r[3]])
            if b and s > b:
                warn.append(f"「{name}」超支 {fmt(round(s - b, 4))} 万元（{s / b:.0%}），要写调整依据，超过规定比例的要报批")
            if not b and s:
                warn.append(f"「{name}」没有预算却支出了 {fmt(s)} 万元，要写调整依据")
        rt = ts / tb if tb else 0
        keep("w", round(tb, 2), round(ts, 2), round(tb - ts, 2))
        keep("%", round(rt * 100, 1))
        rows.append(["合计", fmt(round(tb, 4)), fmt(round(ts, 4)), f"{rt:.1%}", fmt(round(tb - ts, 4)), ""])
        lines += md_table(["科目", "预算（万元）", "已支出（万元）", "执行率", "结余（万元）", "说明"], rows) + [""]
        tp = None
        if start and end:
            span = (end - start).days
            tp = min(1.0, max(0.0, (min(today, end) - start).days / span)) if span > 0 else None
        if tp is not None:
            keep("%", round(tp * 100, 1))
            lines += [f"项目时间已过 {tp:.0%}（{start} 至 {end}），经费执行 {rt:.0%}。", ""]
            if kind == "中期" and rt < tp * 0.6:
                warn.append(f"经费执行 {rt:.0%}，明显慢于时间进度 {tp:.0%}，报告里要说明原因和后面的支出计划")
        if kind == "结题" and rt < 0.9:
            warn.append(f"结题时经费执行率 {rt:.0%}，结余 {fmt(round(tb - ts, 4))} 万元，要按单位规定写结余怎么处理")

    prog = data.get("进度", [])
    if prog:
        lines += ["## 进度", ""]
        rows, c = [], Counter()
        for r in prog:
            r = list(r) + [""] * 4
            if not str(r[0]).strip():
                continue
            st = str(r[2]).strip() or "没写"
            c[st] += 1
            due = r[1]
            if isinstance(due, (dt.date, dt.datetime)):
                due = due.strftime("%Y-%m")
            rows.append([r[0], due, st, r[3]])
            m = re.match(r"(\d{4})[-./年](\d{1,2})", str(due))
            if m and "完成" not in st:
                d = dt.date(int(m.group(1)), int(m.group(2)), 28)
                if d < today:
                    warn.append(f"「{r[0]}」计划 {due} 完成，现在是「{st}」，要写延期原因" + ("" if str(r[3]).strip() else "（说明一栏是空的）"))
        lines += md_table(["计划内容", "计划完成时间", "实际情况", "说明"], rows) + [""]
        lines += ["；".join(f"{k} {v} 项" for k, v in c.items()) + "。", ""]
        for v in c.values():
            keep("n", v)
    return lines, warn, nums, plans - nums


def parse_date(s, what):
    if not s:
        return None
    m = re.fullmatch(r"(\d{4})[-./年](\d{1,2})(?:[-./月](\d{1,2})日?)?", s.strip())
    if not m:
        raise hk.UserError(f"{what}写 2025-07 或 2025-07-01 这样")
    return dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3) or 1))


def cmd_template(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    wb = Workbook()
    wb.remove(wb.active)
    widths = {"考核指标": (6, 36, 10, 10, 8, 24), "成果": (8, 36, 18, 26, 10, 10, 10), "经费": (26, 14, 14, 30),
              "进度": (36, 14, 12, 30)}
    for name, head in SHEETS.items():
        ws = wb.create_sheet(name)
        ws.append(head)
        for r in EXAMPLE[name]:
            ws.append(r)
        for c in ws[1]:
            c.font = Font(bold=True)
            c.fill = PatternFill("solid", fgColor="E8F0EA")
        for i, w in enumerate(widths[name]):
            ws.column_dimensions[chr(65 + i)].width = w
    n = wb.create_sheet("说明")
    for t in ("每页的示例行用的时候删掉，照任务书和财务账填。",
              "考核指标：照任务书原文抄，计划值、完成值写数字，单位单独一列；不好量化的（比如「建立一套方法」）计划值写 1、完成值写 1 或 0。",
              "成果：状态写「已发表」「已录用」「已授权」「已受理」「已登记」「已获奖」这类；在审、受理的不算完成。标注本项目写「是」或「否」。",
              "经费：科目照预算书写，金额单位万元，以财务系统的数为准；不要写合计行（程序自己算）。",
              "进度：实际情况写「已完成」「进行中」「未开始」「调整」，延期的在说明里写原因。"):
        n.append([t])
    n.column_dimensions["A"].width = 110
    for row in n.iter_rows():
        row[0].alignment = Alignment(wrap_text=True)
    out = Path(a.out).expanduser() if a.out else Path.cwd()
    f = hk.new_path(out / "项目进展表.xlsx")
    wb.save(f)
    print(f"写好了：{f}\n四页：考核指标、成果、经费、进度。照任务书和财务账填，再跑 tally。")
    return 0


def cmd_tally(a):
    f = hk.need_file(a.file)
    data = read_book(f)
    start, end = parse_date(a.start, "--start"), parse_date(a.end, "--end")
    lines, warn, _, _ = tally(data, a.kind, start, end)
    head = [f"# {a.kind}报告 · 进展汇总", "", f"来源：{f.name}（{dt.date.today()} 汇总）。下面的表可以直接贴进报告。", ""]
    if warn:
        head += ["## 要在报告里说明的", ""] + [f"- {w}" for w in warn] + [""]
    out = Path(a.out).expanduser() if a.out else f.parent
    g = hk.new_path(out / f"{f.stem}_进展汇总.md")
    g.write_text("\n".join(head + lines), encoding="utf-8")
    print(f"汇总好了：{g}")
    for w in warn:
        print(f"  ⚠ {w}")
    print("下一步：outline 出提纲，按提纲写报告（表格从汇总里贴），写好跑 check。")
    return 0


def cmd_outline(a):
    out = Path(a.out).expanduser() if a.out else Path.cwd()
    lines = [f"# {a.title or a.kind + '报告'}", ""]
    for s in OUTLINE[a.kind]:
        t, _, tip = s.partition("（")
        lines += [f"## {t}", "", f"（{tip}" if tip else "", "", "【待补】", ""]
    if a.kind == "中期":
        lines += ["---", "写法：每个研究内容一段，先写计划、再写实际完成了什么（数字、成果名），最后写差距和原因；数字以进展汇总为准。"]
    else:
        lines += ["---", "写法：逐条对照任务书写；成果只列标注本项目的，在审的单列；应用、效益要有证明材料；数字以进展汇总为准。"]
    g = hk.new_path(out / f"{a.title or a.kind + '报告'}_提纲.md")
    g.write_text("\n".join(x for x in lines), encoding="utf-8")
    print(f"提纲：{g}\n照着写，【待补】都换成内容；单位有模板的，按单位模板的章节来，内容照这里的提示写。")
    return 0


NUM_RE = re.compile(r"(\d+(?:\.\d+)?)\s*(篇|项|件|部|个|人|名|次|万元|元|%|％)")
CN_NUM = {"一": 1, "二": 2, "两": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9, "十": 10}


def cmd_check(a):
    f = hk.need_file(a.file, ".md", ".txt", ".docx")
    text = hk.read_text(f)
    body = re.sub(r"^\|.*\|$", "", text, flags=re.M)
    nums, plans = set(), set()
    if a.data:
        data = read_book(hk.need_file(a.data))
        _, _, nums, plans = tally(data, a.kind, parse_date(a.start, "--start"), parse_date(a.end, "--end"))
    bad, warn = [], []
    todo = re.findall(r"【[^】]{0,20}】", text)
    if todo:
        bad.append(f"还有 {len(todo)} 处【】没填：{'、'.join(dict.fromkeys(todo[:5]))}")
    if nums:
        seen = set()
        for m in NUM_RE.finditer(body):
            v = float(m.group(1))
            u = m.group(2)
            if u == "元":
                v = v / 10000
            cat = "w" if "元" in u else "%" if u in "%％" else "n"
            if (cat, v) in seen:
                continue
            seen.add((cat, v))
            ok = any(c == cat and abs(v - x) <= max(0.05, abs(x) * 0.005) for c, x in nums)
            ctx = body[max(0, m.start() - 12):m.end() + 4].replace("\n", " ")
            if not ok and (cat, v) in plans:
                pre = body[max(0, m.start() - 12):m.start()]
                if re.search(r"计划|任务书|预期|目标|拟", pre):
                    continue
                if re.search(r"已|完成|发表|授权|培养|获", pre):
                    bad.append(f"「{m.group(0)}」是任务书的计划值，不是完成值（……{ctx}……）")
                    continue
                ok = True
            if not ok and not re.search(r"(19|20)\d\d", m.group(0)):
                bad.append(f"「{m.group(0)}」进展表里找不到（……{ctx}……），核对一下或在进展表里补上")
        for m in re.finditer(r"([一二两三四五六七八九十])\s*(篇|项|件|人|名)", body):
            v = CN_NUM[m.group(1)]
            if ("n", v) not in nums and ("n", v) not in plans and ("n", v) not in seen:
                ctx = body[max(0, m.start() - 12):m.end() + 4].replace("\n", " ")
                warn.append(f"「{m.group(0)}」进展表里对不上（……{ctx}……）")
    for p in VAGUE:
        for m in re.finditer(re.escape(p), body):
            warn.append(f"空话「{p}」：换成具体做了什么、数字多少；「领先」「填补空白」要有查新报告或鉴定意见")
            break
    if re.search(r"已发表[^。；\n]{0,20}(在审|审稿|投稿)|(在审|审稿|已投)[^。；\n]{0,10}已发表", body):
        warn.append("同一句里既写已发表又写在审，核对一下状态")
    n = len(re.sub(r"\s|[#|*\-]", "", body))
    print(f"{f.name}：约 {n} 字" + (f"，要求 {a.words} 字" if a.words else ""))
    if a.words and not 0.8 * a.words <= n <= 1.2 * a.words:
        warn.append(f"字数 {n}，和要求的 {a.words} 差得多")
    if not a.data:
        warn.append("没给进展表（--data），数字没法核对")
    for x in bad:
        print(f"  ✘ {x}")
    for x in warn:
        print(f"  ⚠ {x}")
    if bad:
        print(f"\n要改 {len(bad)} 处，改完再跑 check。")
        return 1
    print("\n✔ 核对通过" + ("（⚠ 的是建议）" if warn else "") + "。下一步：docx 出 Word。")
    return 0


def add_runs(p, text):
    for part in re.split(r"(\*\*[^*]+\*\*)", text):
        if part.startswith("**") and part.endswith("**"):
            p.add_run(part[2:-2]).bold = True
        elif part:
            p.add_run(part)


def cmd_docx(a):
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.shared import Pt, RGBColor
    f = hk.need_file(a.file, ".md", ".txt")
    lines = hk.read_text(f).splitlines()
    d = Document()
    st = d.styles["Normal"]
    st.font.name, st.font.size = "宋体", Pt(12)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    for lv in (1, 2, 3):
        h = d.styles[f"Heading {lv}"]
        h.font.name, h.font.color.rgb = "黑体", RGBColor(0, 0, 0)
        h.font.size = Pt({1: 18, 2: 14, 3: 12}[lv])
        h.element.rPr.rFonts.set(qn("w:eastAsia"), "黑体")
    i, todo = 0, 0
    while i < len(lines):
        ln = lines[i].rstrip()
        if ln.startswith("|"):
            tb = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                if not re.fullmatch(r"[\s|:\-]+", lines[i]):
                    tb.append([c.strip() for c in lines[i].strip().strip("|").split("|")])
                i += 1
            w = max(len(r) for r in tb)
            t = d.add_table(rows=len(tb), cols=w)
            t.style = "Table Grid"
            for ri, r in enumerate(tb):
                for ci in range(w):
                    cell = t.cell(ri, ci)
                    cell.text = r[ci] if ci < len(r) else ""
                    for p in cell.paragraphs:
                        for run in p.runs:
                            run.font.size = Pt(10.5)
                            run.bold = ri == 0
            d.add_paragraph()
            continue
        m = re.match(r"(#{1,3})\s+(.*)", ln)
        if ln.strip() == "---" or not ln.strip():
            pass
        elif m:
            hd = d.add_heading(m.group(2), level=len(m.group(1)))
            if len(m.group(1)) == 1:
                hd.alignment = WD_ALIGN_PARAGRAPH.CENTER
        elif re.match(r"\s*[-*]\s+", ln):
            add_runs(d.add_paragraph(style="List Bullet"), re.sub(r"^\s*[-*]\s+", "", ln))
        else:
            p = d.add_paragraph()
            p.paragraph_format.first_line_indent = Pt(24)
            p.paragraph_format.line_spacing = 1.5
            add_runs(p, ln.strip())
        todo += ln.count("【")
        i += 1
    out = Path(a.out).expanduser() if a.out else f.parent
    g = hk.new_path(out / f"{re.sub(r'_提纲$', '', f.stem)}.docx")
    d.save(g)
    print(f"写好了：{g}" + (f"\n⚠ 里面还有 {todo} 处【】没填" if todo else ""))
    print("单位有模板的，把内容贴进单位模板；封面、签字页、盖章页按单位要求另做。")
    return 0


def doctor():
    print(f"Python {platform.python_version()}（{platform.system()}）")
    import docx  # noqa: F401
    import openpyxl  # noqa: F401
    print("Word、Excel 组件：有")
    print("这个技能不联网、不用 Key，进展表和报告不上传。")
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="midreport.py")
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("template", help="生成项目进展表（Excel）")
    c.add_argument("--out")
    for nm in ("tally", "check"):
        c = s.add_parser(nm)
        c.add_argument("file")
        c.add_argument("--kind", choices=("中期", "结题"), default="中期")
        c.add_argument("--start", help="项目开始，如 2025-01")
        c.add_argument("--end", help="项目结束，如 2027-12")
        if nm == "check":
            c.add_argument("--data", help="项目进展表.xlsx")
            c.add_argument("--words", type=int)
        else:
            c.add_argument("--out")
    c = s.add_parser("outline", help="出提纲")
    c.add_argument("kind", choices=("中期", "结题"))
    c.add_argument("--title")
    c.add_argument("--out")
    c = s.add_parser("docx", help="出 Word")
    c.add_argument("file")
    c.add_argument("--out")
    return hk.run(p, {"template": cmd_template, "tally": cmd_tally, "outline": cmd_outline, "check": cmd_check,
                      "docx": cmd_docx}, argv)


if __name__ == "__main__":
    sys.exit(main())
