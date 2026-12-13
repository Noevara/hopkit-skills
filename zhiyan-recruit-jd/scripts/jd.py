"""招聘·JD：按岗位出招聘信息（可粘贴文字 + Word）、面试题和评分表（Word + Excel），汇总几位面试官的打分排名；检查招聘信息、面试题里性别、年龄、婚育、户籍、乙肝等歧视性要求和收费、不缴社保等违法写法。本机运行，不联网。"""
from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path

import hk_route as hk
from jd_tpl import DEFAULT_DIMS, GENERAL_Q, NO_ASK, P, TIPS

FIELDS = [
    ("公司名", "招聘信息里写的公司名；不写就不出现", None),
    ("岗位名", "对外显示的岗位名，不填用模板名，比如 小红书运营", None),
    ("人数", "招几个", None),
    ("地点", "工作地点，写到区或者具体地址", None),
    ("薪资", "比如 6000-9000、6k-9k、8千-1.2万、200元/天", None),
    ("薪资构成", "底薪、提成、绩效、年终奖怎么算", None),
    ("上班时间", "比如 9:00-18:00", None),
    ("休息", "双休 / 排班月休 6 天 / 做五休二……", None),
    ("试用期", "", "按劳动合同期限约定，最长不超过 6 个月，试用期工资不低于转正工资的 80%"),
    ("社保", "", "入职即缴纳社会保险"),
    ("福利", "法定以外的：公积金、餐补、包住、年终奖、带薪年假……用、隔开", None),
    ("学历", "确实需要才写，比如 大专及以上", None),
    ("经验", "比如 1 年以上同类经验 / 接受应届生", None),
    ("公司介绍", "两三句：做什么、多少人、有什么特点", None),
]
DISCLAIM = "检查按关键词和常见规定做，只作参考；拿不准的问当地人社部门（12333）。"


def norm_pos(name):
    t = (name or "").strip()
    if t in P:
        return t
    for k, v in P.items():
        if t in v["alias"] or any(a and a in t for a in [k] + v["alias"] if len(a) >= 2):
            return k
    return None


def pos_or_die(name, allow_custom=False):
    k = norm_pos(name)
    if k or allow_custom:
        return k
    raise hk.UserError(f"没有「{name}」的模板。跑 positions 看有哪些；别的岗位用 --duty 和 --need 自己写职责和要求")


def read_data(a):
    data = {}
    if getattr(a, "data", None):
        f = hk.need_file(a.data, ".txt", ".json", ".md")
        if f.suffix.lower() == ".json":
            try:
                data.update({str(k): str(v) for k, v in json.loads(f.read_text(encoding="utf-8")).items() if v not in (None, "")})
            except json.JSONDecodeError as e:
                raise hk.UserError(f"{f.name} 不是有效的 JSON：{e}") from None
        else:
            for line in f.read_text(encoding="utf-8-sig").splitlines():
                m = re.match(r"\s*([^#：:=][^：:=]*)[：:=](.*)", line)
                if m and m[2].strip():
                    data[m[1].strip()] = m[2].strip()
    for x in getattr(a, "set", None) or []:
        m = re.match(r"([^：:=]+)[：:=](.*)", x)
        if not m:
            raise hk.UserError(f"「{x}」看不懂，写成 名称=内容，比如 薪资=6000-9000")
        data[m[1].strip()] = m[2].strip()
    known = {k for k, *_ in FIELDS}
    bad = [k for k in data if k not in known]
    if bad:
        raise hk.UserError(f"不认识的名称：{'、'.join(bad)}。能填的：{'、'.join(known)}")
    return data


def _num(s):
    s = s.strip().lower()
    m = re.fullmatch(r"(\d+(?:\.\d+)?)\s*(k|千|w|万)?", s)
    if not m:
        return None
    v = float(m[1])
    return v * {"k": 1000, "千": 1000, "w": 10000, "万": 10000}.get(m[2] or "", 1)


def parse_pay(s):
    """返回 (下限, 上限, 单位, 规范写法) 或 None"""
    t = re.sub(r"\s+", "", s or "")
    if not t or "面议" in t:
        return None
    unit = "天" if re.search(r"/天|每天|日薪|元/日", t) else "时" if re.search(r"/时|/小时|时薪", t) else "月"
    t2 = re.sub(r"元|/月|/天|/日|/小时|/时|每月|每天|月薪|日薪|时薪|薪资|工资|底薪|：|:", "", t)
    parts = re.split(r"[-~～至到—]+", t2)
    if len(parts) == 2 and parts[0] and parts[1]:
        a_, b_ = parts
        if re.fullmatch(r"\d+(?:\.\d+)?", a_) and re.search(r"[kKwW千万]$", b_):
            a_ += b_[-1]
        lo, hi = _num(a_), _num(b_)
    elif len(parts) == 1:
        lo = hi = _num(parts[0])
    else:
        lo = hi = None
    if lo is None or hi is None:
        return None
    lo, hi = min(lo, hi), max(lo, hi)
    f = lambda v: f"{v:,.0f}" if v >= 1000 else f"{v:g}"
    txt = f"{f(lo)} 元/{unit}" if lo == hi else f"{f(lo)}～{f(hi)} 元/{unit}"
    return lo, hi, unit, txt


def validate(data):
    out = []
    pay = data.get("薪资", "")
    if not pay:
        out.append(("⚠", "没写薪资。写清楚范围（底薪、提成怎么算），投递的人会多很多"))
    elif "面议" in pay:
        out.append(("⚠", "薪资写的「面议」，求职者看不到数会直接划走，建议写范围"))
    else:
        p = parse_pay(pay)
        if not p:
            out.append(("⚠", f"薪资「{pay}」看不懂，照原样写进去了；建议写成 6000-9000 或 6k-9k"))
        else:
            lo, hi, unit, _ = p
            if unit == "月" and lo < 2200:
                out.append(("⚠", f"月薪下限 {lo:g} 元，可能低于当地最低工资标准，核对一下当地标准（全日制岗位不能低于）"))
            if lo and hi / lo > 2:
                out.append(("⚠", f"薪资范围 {lo:g}～{hi:g} 差了 {hi / lo:.1f} 倍，范围太大像在凑数；写清楚底薪和提成规则"))
    if data.get("人数") and not re.fullmatch(r"\d+|若干", data["人数"]):
        out.append(("⚠", "人数写一个数字"))
    for k in ("地点", "上班时间", "休息"):
        if not data.get(k):
            out.append(("·", f"没写{k}，求职者很关心，建议补上"))
    return out


def jd_parts(data, pos, duty=None, need=None):
    t = P.get(pos) if pos else None
    duty = duty or (t["duty"] if t else [])
    need = list(need or (t["need"] if t else []))
    if data.get("学历"):
        need.insert(0, data["学历"])
    if data.get("经验"):
        need.insert(1 if data.get("学历") else 0, data["经验"])
    title = data.get("岗位名") or pos or "岗位"
    pay = data.get("薪资", "")
    pp = parse_pay(pay)
    head = []
    head.append(("岗位", title + (f"（{data['人数']} 人）" if data.get("人数", "").isdigit() else "")))
    if pay:
        head.append(("薪资", (pp[3] if pp else pay) + (f"，{data['薪资构成']}" if data.get("薪资构成") else "")))
    if data.get("地点"):
        head.append(("地点", data["地点"]))
    if data.get("上班时间") or data.get("休息"):
        head.append(("时间", "，".join(x for x in (data.get("上班时间"), data.get("休息")) if x)))
    ben = [data.get("社保") or "入职即缴纳社会保险", "试用期" + (data.get("试用期") or FIELDS[8][2]).removeprefix("试用期")]
    ben += [x.strip() for x in re.split(r"[、，,；;\n]", data.get("福利", "")) if x.strip()]
    return title, head, duty, need, ben


def jd_text(data, pos, duty=None, need=None):
    title, head, duty, need, ben = jd_parts(data, pos, duty, need)
    L = [f"【{k}】{v}" for k, v in head]
    L += ["", "【岗位职责】"] + [f"{i}. {x}" for i, x in enumerate(duty, 1)]
    if need:
        L += ["", "【任职要求】"] + [f"{i}. {x}" for i, x in enumerate(need, 1)]
    L += ["", "【福利待遇】"] + [f"· {x}" for x in ben]
    if data.get("公司介绍") or data.get("公司名"):
        L += ["", "【公司介绍】", (data.get("公司名", "") + ("：" if data.get("公司名") and data.get("公司介绍") else "") + data.get("公司介绍", "")).strip()]
    return title, "\n".join(L) + "\n"


# ---------- Word / Excel ----------

class Doc:
    def __init__(self):
        from docx import Document
        from docx.shared import Cm
        self.d = Document()
        s = self.d.sections[0]
        s.page_width, s.page_height = Cm(21), Cm(29.7)
        s.top_margin = s.bottom_margin = Cm(2.2)
        s.left_margin = s.right_margin = Cm(2.4)

    def run(self, p, text, size=11, font="宋体", bold=False, color=None):
        from docx.oxml.ns import qn
        from docx.shared import Pt, RGBColor
        r = p.add_run(text)
        r.font.name = "Times New Roman"
        r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), font)
        r.font.size = Pt(size)
        r.bold = bold
        if color:
            r.font.color.rgb = RGBColor(*color)
        return r

    def p(self, text="", size=11, font="宋体", bold=False, center=False, before=0, after=2, color=None, brk=False):
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.shared import Pt
        q = self.d.add_paragraph()
        f = q.paragraph_format
        f.line_spacing = 1.4
        f.space_before, f.space_after = Pt(before), Pt(after)
        f.page_break_before = brk
        if center:
            q.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if text:
            self.run(q, text, size, font, bold, color)
        return q

    def h(self, text, size=13, brk=False):
        q = self.p(text, size, "黑体", True, before=10, after=4, brk=brk)
        q.paragraph_format.keep_with_next = True
        return q

    def table(self, head, rows, widths=None, size=10.5, row_h=None):
        from docx.shared import Cm
        allr = ([head] if head else []) + rows
        t = self.d.add_table(rows=len(allr), cols=len(allr[0]))
        t.style = "Table Grid"
        t.autofit = False
        for i, r in enumerate(allr):
            hd = bool(head) and i == 0
            if row_h and not hd:
                t.rows[i].height = Cm(row_h)
            for j, v in enumerate(r):
                c = t.cell(i, j)
                c.paragraphs[0].text = ""
                self.run(c.paragraphs[0], str(v), size, "黑体" if hd or (not head and j == 0) else "宋体", hd or (not head and j == 0))
                if widths:
                    c.width = Cm(widths[j])
        if widths:
            for j, w in enumerate(widths):
                t.columns[j].width = Cm(w)
        self.p()
        return t

    def save(self, out):
        self.d.save(str(out))


def xl_scoresheet(out, title, dims, cands, n_rows=12):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter as L
    from openpyxl.worksheet.datavalidation import DataValidation
    wb = Workbook()
    ws = wb.active
    ws.title = "评分表"
    head = ["序号", "候选人", "面试官"] + [f"{d}({w})" for d, w in dims] + ["加权总分", "结论", "备注"]
    ws.append([f"{title} 面试评分表：每项打 1～5 分，加权总分满分 100；每位面试官各填一份（或各占一行），填完用 rank 命令汇总"])
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(head))
    ws["A1"].font = Font(bold=True, size=12)
    ws["A1"].alignment = Alignment(wrap_text=True, vertical="center")
    ws.row_dimensions[1].height = 34
    ws.append(head)
    thin = Side(style="thin", color="999999")
    fill = PatternFill("solid", fgColor="DCE6F1")
    for j in range(1, len(head) + 1):
        c = ws.cell(2, j)
        c.font, c.fill = Font(bold=True), fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[2].height = 32
    nd = len(dims)
    first, last = L(4), L(3 + nd)
    wrow = ",".join(str(w) for _, w in dims)
    rows = max(n_rows, len(cands))
    for i in range(rows):
        r = 3 + i
        ws.cell(r, 1, i + 1)
        if i < len(cands):
            ws.cell(r, 2, cands[i])
        terms = "+".join(f"{L(4 + j)}{r}/5*{w}" for j, (_, w) in enumerate(dims))
        ws.cell(r, 4 + nd, f'=IF(COUNT({first}{r}:{last}{r})={nd},ROUND({terms},1),"")')
    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="5", showErrorMessage=True,
                        errorTitle="1～5 分", error="每项打 1～5 的整数")
    ws.add_data_validation(dv)
    dv.add(f"{first}3:{last}{2 + rows}")
    dv2 = DataValidation(type="list", formula1='"录用,待定,不录用"', allow_blank=True)
    ws.add_data_validation(dv2)
    dv2.add(f"{L(5 + nd)}3:{L(5 + nd)}{2 + rows}")
    for r in range(2, 3 + rows):
        for j in range(1, len(head) + 1):
            ws.cell(r, j).border = Border(left=thin, right=thin, top=thin, bottom=thin)
            if r > 2 and j != len(head):
                ws.cell(r, j).alignment = Alignment(horizontal="center")
    widths = [6, 12, 10] + [11] * nd + [10, 9, 28]
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[L(j)].width = w
    ws.freeze_panes = "D3"
    s2 = wb.create_sheet("打分标准")
    s2.append(["分数", "含义"])
    for row in SCALE:
        s2.append(list(row))
    s2.append([])
    s2.append(["维度", "权重"])
    for d, w in dims:
        s2.append([d, w])
    s2.column_dimensions["A"].width = 16
    s2.column_dimensions["B"].width = 60
    wb.save(str(out))


SCALE = [(5, "远超岗位要求，能举出有说服力的具体例子"), (4, "符合要求，有相关例子，个别地方欠缺"), (3, "基本符合，例子不够具体，需要培训"),
         (2, "明显欠缺，回答空泛"), (1, "不符合，或者答不上来")]


# ---------- 命令 ----------

def cmd_positions(a):
    print("有模板的岗位（写别名也认）：")
    for k, v in P.items():
        print(f"  {k}：{'、'.join(v['alias'][:6])}")
    print("\n别的岗位：draft 任意岗位名 --duty \"职责1\" \"职责2\" --need \"要求1\" \"要求2\"")
    print("能填的信息（draft --set 名称=内容）：")
    for k, hint, d in FIELDS:
        print(f"  {k}" + (f"：{hint}" if hint else "") + (f"（不填就写：{d}）" if d else ""))
    return 0


def cmd_draft(a):
    data = read_data(a)
    pos = pos_or_die(a.position, allow_custom=bool(a.duty))
    if not pos and not a.duty:
        raise hk.UserError("没有这个岗位的模板，用 --duty 写职责")
    data.setdefault("岗位名", a.position.strip())
    title, txt = jd_text(data, pos, a.duty, a.need)
    stem = Path(a.out).expanduser() if a.out else Path.cwd() / f"招聘_{title}"
    stem = stem.with_suffix("")
    ftxt = hk.new_path(stem.with_suffix(".txt"))
    ftxt.write_text(txt, encoding="utf-8")
    d = Doc()
    t, head, duty, need, ben = jd_parts(data, pos, a.duty, a.need)
    if data.get("公司名"):
        d.p(data["公司名"], 12, "黑体", center=True, color=(90, 90, 90))
    d.p(f"招聘：{t}", 20, "黑体", True, center=True, after=10)
    d.table(None, [[k, v] for k, v in head], widths=[2.5, 13.7])
    for name, items, mark in (("岗位职责", duty, "num"), ("任职要求", need, "num"), ("福利待遇", ben, "dot")):
        if not items:
            continue
        d.h(name)
        for i, x in enumerate(items, 1):
            d.p(f"{i}. {x}" if mark == "num" else f"· {x}")
    if data.get("公司介绍"):
        d.h("公司介绍")
        d.p(data["公司介绍"])
    fdoc = hk.new_path(stem.with_suffix(".docx"))
    d.save(fdoc)
    print(txt)
    print(f"可粘贴的文字：{ftxt}\nWord（打印、张贴）：{fdoc}")
    probs = validate(data) + [x for x in check_text(txt) if x[0] != "·"]
    for lv, m in probs:
        print(f"{lv} {m}")
    print("\n发布前核对：")
    for x in TIPS:
        print("· " + x)
    print("\n面试题和评分表：interview " + a.position.strip())
    return 0


def interview_kit(a, pos):
    t = P.get(pos) if pos else None
    dims = (t["dims"] if t and t["dims"] else DEFAULT_DIMS)
    if a.dims:
        dims = []
        for x in a.dims:
            m = re.fullmatch(r"(.+?)[=:：](\d+)", x)
            if not m:
                raise hk.UserError(f"维度「{x}」写成 名称=权重，比如 专业能力=40")
            dims.append((m[1], int(m[2])))
    tot = sum(w for _, w in dims)
    if tot != 100:
        raise hk.UserError(f"维度权重加起来是 {tot}，要等于 100")
    n = max(1, min(a.n, len(GENERAL_Q)))
    gq = GENERAL_Q[:n]
    pq = (t["qs"] if t else []) + [(q, "自己补充：听什么") for q in (a.q or [])]
    return dims, gq, pq


def cmd_interview(a):
    pos = pos_or_die(a.position, allow_custom=True)
    title = a.title or a.position.strip()
    dims, gq, pq = interview_kit(a, pos)
    if not pos and not a.q:
        print(f"⚠ 没有「{a.position}」的专业题模板，只出了通用题；用 --q \"问题1\" \"问题2\" 补专业题")
    cands = a.candidates or []
    stem = (Path(a.out).expanduser() if a.out else Path.cwd() / f"面试_{title}").with_suffix("")
    d = Doc()
    d.p(f"{title} 面试题和评分表", 18, "黑体", True, center=True, after=8)
    d.h("一、流程（一个人约 40 分钟）")
    for x in ["开场 3 分钟：介绍自己和公司、岗位，说明大概流程。",
              "通用题 10 分钟：了解经历和动机。",
              "专业题 15 分钟：每题追问「当时具体怎么做的」「结果是多少」，听例子，不听口号。",
              "现场测试 10 分钟（有的岗位）：试讲、试菜、打字、作品讲解等。",
              "候选人提问 2 分钟，告诉对方几天内给答复。",
              "面试完马上各自打分，不要先讨论再打分。"]:
        d.p("· " + x)
    d.h("二、通用题")
    for i, (q, look) in enumerate(gq, 1):
        d.p(f"{i}. {q}", bold=True)
        d.p(f"　听什么：{look}", 10, color=(100, 100, 100))
    if pq:
        d.h("三、专业题")
        for i, (q, look) in enumerate(pq, 1):
            d.p(f"{i}. {q}", bold=True)
            d.p(f"　听什么：{look}", 10, color=(100, 100, 100))
    d.h(("四" if pq else "三") + "、这些不要问")
    for x in NO_ASK:
        d.p("✘ " + x)
    d.p("个人基本信息（姓名、联系方式、学历、工作经历）可以问；和工作无关的私事不要问，也不要记在评分表上。", 10)
    d.h(("五" if pq else "四") + "、打分标准（每项 1～5 分）")
    d.table(["分数", "含义"], [[str(s), m] for s, m in SCALE], widths=[2, 14])
    d.table(["评分维度", "权重"], [[x, str(w)] for x, w in dims], widths=[10, 6])
    for c in (cands or [""]):
        d.h(f"面试评分表　候选人：{c or '＿＿＿＿＿＿'}　面试官：＿＿＿＿＿＿　日期：＿＿＿＿", 12, brk=True)
        d.table(["维度（权重）", "1", "2", "3", "4", "5", "依据（记下具体例子）"],
                [[f"{x}（{w}）", "□", "□", "□", "□", "□", ""] for x, w in dims], widths=[3.6, 1, 1, 1, 1, 1, 6.6], row_h=1.6)
        d.p("加权总分：＿＿＿＿（每项得分 ÷ 5 × 权重，加起来，满分 100）")
        d.p("结论：□ 录用　　□ 待定　　□ 不录用")
        d.p("优点：", before=6)
        d.p("顾虑：", before=18)
    fdoc = hk.new_path(stem.with_suffix(".docx"))
    d.save(fdoc)
    fx = hk.new_path(stem.with_suffix(".xlsx"))
    xl_scoresheet(fx, title, dims, cands)
    print(f"面试题和纸质评分表（Word）：{fdoc}")
    print(f"电子评分表（Excel，打分自动算总分）：{fx}")
    print(f"通用题 {len(gq)} 道、专业题 {len(pq)} 道；评分维度：" + "、".join(f"{x} {w}" for x, w in dims))
    print("几位面试官各填一份 Excel，填完：rank 表1.xlsx 表2.xlsx …")
    bad = [m for lv, m in check_text("\n".join(q for q, _ in pq)) if lv == "✘"]
    for m in bad:
        print("✘ 专业题里：" + m)
    return 0


def read_scores(f):
    from openpyxl import load_workbook
    wb = load_workbook(str(f), data_only=True)
    ws = wb["评分表"] if "评分表" in wb.sheetnames else wb.active
    hr = None
    for r in range(1, min(ws.max_row, 10) + 1):
        if any(str(ws.cell(r, j).value or "").strip() == "候选人" for j in range(1, ws.max_column + 1)):
            hr = r
            break
    if not hr:
        raise hk.UserError(f"{f.name} 里没找到「候选人」这一列，用 interview 出的评分表填")
    cols, dims, ci, ii = {}, [], None, None
    for j in range(1, ws.max_column + 1):
        h = str(ws.cell(hr, j).value or "").strip()
        m = re.fullmatch(r"(.+?)[（(](\d+)[)）]", h)
        if h == "候选人":
            ci = j
        elif h == "面试官":
            ii = j
        elif m:
            dims.append((m[1], int(m[2])))
            cols[m[1]] = j
    if not dims:
        raise hk.UserError(f"{f.name} 表头里没有「维度(权重)」这样的列")
    rows = []
    for r in range(hr + 1, ws.max_row + 1):
        c = str(ws.cell(r, ci).value or "").strip()
        if not c:
            continue
        sc = {}
        for d, _ in dims:
            v = ws.cell(r, cols[d]).value
            try:
                v = float(v)
            except (TypeError, ValueError):
                continue
            if not 1 <= v <= 5:
                raise hk.UserError(f"{f.name} 第 {r} 行 {c} 的「{d}」打了 {v:g} 分，要 1～5")
            sc[d] = v
        who = str(ws.cell(r, ii).value or "").strip() if ii else ""
        rows.append((c, who or f.stem, sc))
    return dims, rows


def cmd_rank(a):
    files = [hk.need_file(x, ".xlsx") for x in a.files]
    dims, allrows = None, []
    for f in files:
        d, rows = read_scores(f)
        if dims and [x for x, _ in d] != [x for x, _ in dims]:
            raise hk.UserError(f"{f.name} 的评分维度和第一份不一样，同一个岗位要用同一份评分表")
        dims = dims or d
        allrows += rows
    if not allrows:
        raise hk.UserError("评分表里还没有打分")
    by = {}
    for c, who, sc in allrows:
        by.setdefault(c, []).append((who, sc))
    res, warn = [], []
    for c, lst in by.items():
        avg, spread = {}, []
        for d, _ in dims:
            vals = [sc[d] for _, sc in lst if d in sc]
            if vals:
                avg[d] = sum(vals) / len(vals)
                if max(vals) - min(vals) >= 2:
                    spread.append(f"{d}（{'、'.join(f'{w} {sc[d]:g}' for w, sc in lst if d in sc)}）")
        miss = [d for d, _ in dims if d not in avg]
        total = round(sum(avg[d] / 5 * w for d, w in dims if d in avg), 1)
        res.append((c, total, len(lst), avg, miss))
        if spread:
            warn.append(f"⚠ {c}：面试官打分差得多——" + "；".join(spread) + "，建议一起说说各自的依据")
        if miss:
            warn.append(f"⚠ {c}：{'、'.join(miss)} 没人打分，总分偏低")
    res.sort(key=lambda x: -x[1])
    print(f"{'名次':<4}{'候选人':<10}{'总分':>6}  评分人数  " + "  ".join(d for d, _ in dims))
    for i, (c, tot, n, avg, _) in enumerate(res, 1):
        print(f"{i:<5}{c:<10}{tot:>7}  {n:^8}  " + "  ".join(f"{avg.get(d, 0):.1f}".center(len(d) * 2) for d, _ in dims))
    for w in warn:
        print(w)
    from openpyxl import Workbook
    from openpyxl.styles import Font
    wb = Workbook()
    ws = wb.active
    ws.title = "汇总"
    ws.append(["名次", "候选人", "加权总分", "评分人数"] + [f"{d}({w})平均" for d, w in dims])
    for c in ws[1]:
        c.font = Font(bold=True)
    for i, (c, tot, n, avg, _) in enumerate(res, 1):
        ws.append([i, c, tot, n] + [round(avg[d], 2) if d in avg else None for d, _ in dims])
    ws2 = wb.create_sheet("明细")
    ws2.append(["候选人", "面试官"] + [d for d, _ in dims])
    for c, who, sc in allrows:
        ws2.append([c, who] + [sc.get(d) for d, _ in dims])
    if warn:
        ws3 = wb.create_sheet("要商量的")
        for w in warn:
            ws3.append([w])
    for s in wb.worksheets:
        s.column_dimensions["B"].width = 14
    out = hk.new_path(Path(a.out).expanduser().with_suffix(".xlsx") if a.out else Path.cwd() / "面试汇总.xlsx")
    wb.save(str(out))
    print(f"\n汇总表：{out}\n分数只是参考，最后结合依据一起商量；没录用的也给对方一个答复。")
    return 0


# 检查：(正则, 级别, 说明, 是否看否定词)
NEG = r"不限|不得|不问|不查|不要求|不歧视|不看|欢迎|均可|皆可|都可以|无要求|不论|不分|不做|不会|不收|不需|无需|免费|公司承担|公司出|由公司"
RISK = [
    (r"(?:限|仅限|只招|只要|要求|招聘)\s*(?:男|女)(?![装鞋包款式科])(?:性|士|生)?(?!女不限|女均可)|(?<![男女])(?:男|女)(?:性|士|生)?优先|性别[:：]?\s*(?:男|女)(?![女/、]|不限)|(?<![男女])(?:男|女)(?:性|士|生)\s*(?:\d+|[一二三四五六七八九十两]|若干)\s*(?:名|人)", "✘",
     "不能限定性别或「男性优先」（就业促进法第二十七条，妇女权益保障法第四十三条）；违反的可能被责令改正，拒不改正或情节严重的罚一万到五万元（妇女权益保障法第八十三条）。只有国家规定不适合女性的工种（如矿山井下）除外。改法：删掉，写岗位实际要求（比如「能搬运 25 公斤货物」）", True),
    (r"已婚已育|已婚|未婚|已育|未育|婚育|婚否|怀孕|要孩子|生孩子|生二胎|生三胎|男朋友|女朋友|有无对象|有没有对象|结婚(?!礼金|红包|贺礼|假)|妊娠|孕检", "✘",
     "不能把婚育状况当录用条件，面试也不能问婚育（妇女权益保障法第四十三条），不能做妊娠测试。改法：删掉", True),
    (r"乙肝|肝功能|携带者|HBsAg|大三阳|小三阳", "✘",
     "不能以是乙肝病毒携带者为由拒绝录用，入职体检一般不能查乙肝五项（就业促进法第三十条；国家规定的特殊岗位除外）", True),
    (r"汉族|(?:限|仅限|只招)[^。；\n]{0,2}族|宗教|信仰|少数民族", "✘",
     "不能因民族、种族、宗教信仰区别对待（就业促进法第三条、第二十八条）", True),
    (r"[一-龥]{2,3}(?:人|籍)\s*(?:勿扰|勿投|不要|不招|免谈|谢绝)|(?:不要|不招|不收|谢绝)[一-龥]{2,3}(?:人|籍)(?![员才])", "✘",
     "按籍贯、地域拒绝求职者属于就业歧视，已有法院判用人单位赔偿的案例（杭州互联网法院「河南人」案）", True),
    (r"(?:本地|本市|本省|本区)(?:户口|户籍|人)|户口|户籍|城镇户口|农村户口", "⚠",
     "限定户籍可能构成就业歧视（就业促进法第三条、第三十一条），农村劳动者享有和城镇劳动者平等的就业权；除非岗位有法定要求，建议删掉", True),
    (r"(?:\d{2})\s*(?:周)?岁\s*(?:以下|以内|以上|之间|上下)|(?:\d{2})\s*[-~～至到]\s*(?:\d{2})\s*(?:周)?岁|年龄[^。；\n]{0,6}\d{2}|(?:\d{2})后(?:优先)?(?!台|端)|年轻", "⚠",
     "国家法律没有直接禁止写年龄，但人社部门要求不得设置歧视性条件，招聘平台大多不允许写年龄限制，还会把能干的人挡在外面。改法：写经验、体力、证书这类实际要求", True),
    (r"身高\s*\d{3}|身高[^。；\n]{0,4}(?:以上|以下)|五官端正|颜值|长相|身材|体重|相貌|容貌|气质佳", "⚠",
     "身高、长相要求和多数岗位无关，有就业歧视的风险；确实需要的（比如礼仪、模特）写清楚和工作的关系", True),
    (r"985|211|双一流|第一学历|统招全日制|全日制统招|名校", "·",
     "学历门槛不违法，但会挡掉很多能干的人；确实需要再写，并写清原因", True),
    (r"(?:押金|保证金|培训费|服装费|工装费|工衣费|报名费|资料费|介绍费|中介费|上岗费|办卡费)[^。；，\n]{0,8}(?:自理|自付|自费|自己出|由个人|个人承担|需交|需缴|交纳|缴纳|收取|扣)|(?:交|缴|收取?|收)[^。；，\n]{0,4}(?:押金|保证金|培训费|服装费|工装费|工衣费|报名费|资料费|介绍费|中介费|上岗费)", "✘",
     "招人不能以任何名义向求职者收钱（押金、保证金、培训费、服装费等），违反的由劳动部门责令退还并罚款（劳动合同法第九条、第八十四条）；招聘信息里有收费，求职者也会当成骗局", True),
    (r"体检费[^。；，\n]{0,6}(?:自理|自付|自费|个人|自己)", "⚠",
     "入职体检多地要求由用人单位承担；让求职者自己出容易引起纠纷，建议公司出或入职后报销", True),
    (r"不签(?:劳动)?合同|无(?:劳动)?合同|不(?:缴|交|买|上)[^。；，\n]{0,2}(?:社保|社会保险|五险)|无社保|社保自愿|自愿(?:放弃|不缴|不交)|试用期[^。；，\n]{0,6}(?:不(?:缴|交|买|上)|无)(?:社保|五险)|转正后[^。；，\n]{0,4}(?:缴|交|买|上)(?:社保|五险)|试用期[^。；，\n]{0,4}(?:不签|无)合同", "✘",
     "全职员工自用工起一个月内要签书面劳动合同，社保从入职就要缴，试用期也一样（劳动合同法第十条、第十九条，社会保险法第五十八条）", True),
    (r"无加班费|加班不(?:计|算|给|付)|不(?:支付|给|发)加班费|自愿加班|义务加班", "✘",
     "安排加班就要付加班费或安排补休（劳动法第四十四条）", True),
    (r"996|大小周|单休|每天工作\s*1[0-2]\s*(?:个)?小时|接受(?:长期)?加班|经常加班", "⚠",
     "每天超过 8 小时、每周超过 40 小时的部分是加班，要付加班费；写了这些投递会少，建议写清楚加班怎么算", True),
    (r"月入(?:过万|上万|\d+万|[一二三四五六七八九十两]万)|日赚|日入|躺赚|轻松月入|轻松赚|高薪[^。；，\n]{0,6}(?:无需|不需|零)经验|刷单|打字员[^。；，\n]{0,8}(?:日结|兼职)|在家[^。；，\n]{0,4}(?:兼职|赚钱)|宝妈兼职|(?:无责任)?底薪\s*\d+[^。；，\n]{0,4}(?:上不封顶)", "⚠",
     "夸大收入或像网上兼职骗局的说法，求职者会警惕，平台也可能下架；写实际的底薪、提成算法和过去员工的真实收入范围", False),
    (r"微信|vx|VX|V信|wx(?![a-z])|加我|QQ|qq号|(?<!\d)1[3-9]\d{9}(?!\d)|二维码|扫码", "⚠",
     "招聘平台一般不允许在职位描述里留微信、手机号、二维码，可能被下架或限流；联系方式在平台里沟通", False),
    (r"抗压能力强|狼性|能吃苦耐劳[^。；，\n]{0,4}加班|服从(?:公司)?(?:一切|任何)安排", "·",
     "这类写法会劝退不少人，写具体的工作强度和安排更好", False),
]
NEED = [
    (r"薪|工资|底薪|\d+\s*[-~～至到]\s*\d+\s*[kK元千万]|[kK]\s*[-~～]|元/", "⚠", "没看到薪资。写清范围（底薪、提成），投递会多很多"),
    (r"职责|负责|工作内容", "⚠", "没看到岗位职责，求职者不知道要做什么"),
    (r"地点|地址|位于|办公|[一-龥]{2}(?:市|区|县|镇)", "·", "没看到工作地点"),
]
PROBATION = re.compile(r"试用期[^。；\n]{0,8}?(\d+|[一二三四五六七八九十]+)\s*个?月")


def cn_int(s):
    if s.isdigit():
        return int(s)
    d = "一二三四五六七八九"
    if s == "十":
        return 10
    if s.startswith("十"):
        return 10 + d.index(s[1]) + 1
    return d.index(s[0]) + 1 if s[0] in d else 0


def check_text(text):
    text = re.sub(r"[ \t　]+", " ", text)
    res = []
    for pat, lv, msg, neg in RISK:
        for m in re.finditer(pat, text):
            if neg and re.search(NEG, text[max(0, m.start() - 8):m.end() + 6]):
                continue
            res.append((lv, f"「{m[0]}」{msg}"))
            break
    for m in PROBATION.finditer(text):
        n = cn_int(m[1])
        if re.search(r"不(?:超过|得超过)|最长|以内", text[max(0, m.start() - 4):m.end() + 6]):
            continue
        if n > 6:
            res.append(("✘", f"「{m[0]}」试用期最长 6 个月，而且要三年以上的合同才能约定 6 个月（劳动合同法第十九条）"))
        elif n >= 3:
            res.append(("⚠", f"「{m[0]}」试用期 {n} 个月要配合同期限：一年以上不满三年最多 2 个月，三年以上才能到 6 个月"))
        break
    for pat, lv, msg in NEED:
        if not re.search(pat, text):
            res.append((lv, msg))
    if "面议" in text:
        res.append(("⚠", "薪资写「面议」，投递会少很多；写个范围"))
    n = len(re.sub(r"\s", "", text))
    if n > 1500:
        res.append(("·", f"共 {n} 字，太长求职者看不完，职责、要求各留 4～6 条最重要的"))
    order = {"✘": 0, "⚠": 1}
    return sorted(res, key=lambda x: order.get(x[0], 2))


def cmd_check(a):
    if a.text:
        text, name = a.text, "粘贴的文字"
    else:
        if not a.file:
            raise hk.UserError("给一个招聘信息、面试题的文件（Word / txt），或者用 --text 粘贴")
        f = hk.need_file(a.file, ".docx", ".txt", ".md")
        text, name = hk.read_text(f), f.name
    if len(text.strip()) < 10:
        raise hk.UserError("内容太少，看不出写了什么")
    res = check_text(text)
    print(f"检查 {name}：")
    if not res:
        print("  没发现明显的问题。")
    for lv, m in res:
        print(f"{lv} {m}")
    n = sum(1 for lv, _ in res if lv == "✘")
    print(f"\n✘ {n} 条要改（违法或有就业歧视），⚠ 留意，· 参考。按关键词查的，发布前再通读一遍。")
    print(DISCLAIM)
    return 0


LAWS = [
    ("就业促进法第三条", "劳动者依法享有平等就业和自主择业的权利，就业不因民族、种族、性别、宗教信仰等不同而受歧视。"),
    ("就业促进法第二十七条", "用人单位招用人员，除国家规定的不适合妇女的工种或者岗位外，不得以性别为由拒绝录用妇女或者提高对妇女的录用标准；不得在劳动合同中规定限制女职工结婚、生育的内容。"),
    ("就业促进法第三十条", "用人单位招用人员，不得以是传染病病原携带者为由拒绝录用；但经医学鉴定传染病病原携带者在治愈前或者排除传染嫌疑前，不得从事法律、行政法规和国务院卫生行政部门规定禁止从事的易使传染病扩散的工作。"),
    ("就业促进法第三十一条", "农村劳动者进城就业享有与城镇劳动者平等的劳动权利，不得对农村劳动者进城就业设置歧视性限制。"),
    ("妇女权益保障法第四十三条", "用人单位在招录（聘）过程中，不得限定为男性或者规定男性优先；除个人基本信息外，不得进一步询问或者调查女性求职者的婚育情况；不得将妊娠测试作为入职体检项目；不得将限制结婚、生育或者婚姻、生育状况作为录（聘）用条件。"),
    ("妇女权益保障法第八十三条", "用人单位违反上述规定的，由人力资源和社会保障部门责令改正；拒不改正或者情节严重的，处一万元以上五万元以下罚款。"),
    ("劳动合同法第八条", "用人单位招用劳动者时，应当如实告知工作内容、工作条件、工作地点、职业危害、安全生产状况、劳动报酬等；用人单位有权了解劳动者与劳动合同直接相关的基本情况。"),
    ("劳动合同法第九条", "用人单位招用劳动者，不得扣押居民身份证和其他证件，不得要求劳动者提供担保或者以其他名义向劳动者收取财物。"),
    ("劳动合同法第十九条", "试用期：合同三个月以上不满一年的不超过一个月，一年以上不满三年的不超过二个月，三年以上和无固定期限的不超过六个月。"),
    ("社会保险法第五十八条", "用人单位应当自用工之日起三十日内为职工申请办理社会保险登记。"),
]


def cmd_laws(a):
    for k, t in LAWS:
        print(f"· {k}：{t}")
    print("\n法条是摘要，原文以国家法律法规数据库为准。" + DISCLAIM)
    return 0


def doctor():
    import docx
    import openpyxl
    print(f"Python {sys.version.split()[0]}，python-docx {getattr(docx, '__version__', '?')}，openpyxl {openpyxl.__version__}")
    print("这个技能在本机运行，不联网、不用 Key。\n结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="jd.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    s.add_parser("positions", help="有模板的岗位和能填的信息")
    c = s.add_parser("draft", help="出招聘信息：可粘贴文字 + Word")
    c.add_argument("position")
    c.add_argument("--set", nargs="+", metavar="名称=内容")
    c.add_argument("--data", help="信息文件 .txt / .json")
    c.add_argument("--duty", nargs="+", help="自己写职责（覆盖模板）")
    c.add_argument("--need", nargs="+", help="自己写要求（覆盖模板）")
    c.add_argument("--out")
    c = s.add_parser("interview", help="面试题 Word + 评分表 Excel")
    c.add_argument("position")
    c.add_argument("--title", help="显示的岗位名")
    c.add_argument("--n", type=int, default=6, help="通用题几道，默认 6")
    c.add_argument("--q", nargs="+", help="补充自己的专业题")
    c.add_argument("--dims", nargs="+", metavar="维度=权重", help="自定义评分维度，权重加起来 100")
    c.add_argument("--candidates", nargs="+", metavar="姓名", help="候选人名单，会预先填进评分表")
    c.add_argument("--out")
    c = s.add_parser("rank", help="汇总几位面试官的 Excel 评分表，排名次")
    c.add_argument("files", nargs="+")
    c.add_argument("--out")
    c = s.add_parser("check", help="检查招聘信息、面试题里的歧视和违法写法")
    c.add_argument("file", nargs="?")
    c.add_argument("--text")
    s.add_parser("laws", help="用到的法条摘要")
    return hk.run(p, {"positions": cmd_positions, "draft": cmd_draft, "interview": cmd_interview, "rank": cmd_rank,
                      "check": cmd_check, "laws": cmd_laws}, argv)


if __name__ == "__main__":
    sys.exit(main())
