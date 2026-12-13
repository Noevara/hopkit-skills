"""OKR·绩效自评：把写成文字的目标和关键结果整理成带进度公式的 OKR Excel，检查目标是否含糊、关键结果能不能衡量；季度末按 Excel 里的实际值算完成度，出复盘自评 Word；没有 OKR 的出绩效自评表，检查自评里的空话。本机运行，不联网。"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import hk_route as hk

DISCLAIM = "检查按常见的 OKR 写法和关键词做，只作参考；公司有自己的考核规定的，以公司规定为准。"

SAMPLE = """# OKR 示例：一行一个目标（O），下面用 - 开头写 2～4 个关键结果（KR）
# @后面写负责人，可以不写；# 开头的行不算
周期：2027 年第 1 季度
姓名：张三

O1 让小红书成为门店新客的主要来源
- 小红书粉丝从 2000 涨到 8000 @张三
- 小红书带来的到店新客每月达到 300 人
- 笔记平均收藏率从 2% 提高到 5%

O2 让老顾客更愿意回来
- 会员复购率从 25% 提高到 35%
- 顾客投诉每月降到 3 次以下
- 上线会员积分活动

O3 把门店做得更好
- 加强员工培训
- 提升服务质量
"""

NUM = r"(\d+(?:\.\d+)?)\s*(万|千|k|K|w|W)?\s*(%|％)?"
UP_W = r"提升|提高|涨|增加|增长|扩大|做到|达到|突破|超过|不低于|至少"
DOWN_W = r"降|减少|降低|缩短|压缩|控制在|不超过|低于|以下|以内|少于"
VAGUE = r"加强|提升|提高|优化|完善|改善|推进|推动|做好|做强|做大|努力|尽量|争取|积极|全面|进一步|深化|强化|落实|持续|稳步|有效|显著|明显|大幅"
TASK = r"^(?:完成|开展|组织|举办|召开|上线|写|编写|撰写|制定|搭建|建立|建设|设计|开发|做|发布|启动|参加|参与|学习|培训|梳理|整理|调研|研究|跟进|协助|配合)"
BINARY = r"上线|发布|完成|搭建|建立|制定|启动|召开|举办"


def _f(g):
    v = float(g[0]) * {"万": 1e4, "w": 1e4, "W": 1e4, "千": 1e3, "k": 1e3, "K": 1e3}.get(g[1] or "", 1)
    return v, ("%" if g[2] else "")


def parse_kr(t):
    """从一句 KR 里找起点、目标值、单位、方向；找不到数字返回 None 值"""
    s = re.sub(r"\s+", " ", t)
    s2 = re.sub(r"(?:19|20)\d{2}\s*年|第?\s*[1-4一二三四]\s*季度|Q[1-4]|\d{1,2}\s*月\s*\d{1,2}\s*日|\d{1,2}\s*月(?:底|份|前)?|每(?:周|月|天|日|季度|年)", " ", s)
    down = bool(re.search(DOWN_W, s2))
    m = re.search(rf"从\s*{NUM}[^0-9从]{{0,10}}?(?:{UP_W}|{DOWN_W})?\s*(?:到|至|为)\s*{NUM}", s2) or \
        re.search(rf"{NUM}\s*(?:→|->|—>|=>|～|~|到|至)\s*{NUM}", s2)
    if m:
        (a, u1), (b, u2) = _f(m.groups()[:3]), _f(m.groups()[3:])
        return {"start": a, "target": b, "unit": u1 or u2, "down": b < a}
    m = re.search(rf"(?:{UP_W}|{DOWN_W}|为|是|共|累计|新增|每月|每周)\s*(?:到|至)?\s*{NUM}", s2) or re.search(NUM, s2)
    if m:
        g = m.groups()[-3:]
        b, u = _f(g)
        return {"start": None, "target": b, "unit": u, "down": down}
    return {"start": None, "target": None, "unit": "", "down": down}


def parse_okr(text):
    meta, objs, cur = {}, [], None
    for raw in text.splitlines():
        line = raw.rstrip()
        if not line.strip() or line.strip().startswith("#"):
            continue
        st = line.strip()
        m = re.match(r"(周期|季度|时间|姓名|部门|团队|岗位)\s*[:：]\s*(.+)", st)
        if m and not objs:
            meta[{"季度": "周期", "时间": "周期", "团队": "部门"}.get(m[1], m[1])] = m[2].strip()
            continue
        mo = re.match(r"(?:O\s*\d+|O(?=[\s:：.、．])|目标\s*\d*(?=[\s:：.、．)）\d])|Objective\s*\d*)\s*[:：.、．)）]?\s*(.+)", st)
        mk = re.match(r"(?:KR\s*\d*(?:[.-]\d+)?|关键结果\s*\d*(?:[.-]\d+)?|[-*•·+]|\d+(?:\.\d+)?\s*[.、)）．]|[（(]\d+[)）])\s*[:：.、．)）]?\s*(.+)", st, re.I)
        indented = raw[:1] in (" ", "\t", "　")
        if mo and not re.match(r"KR", st, re.I):
            cur = {"o": mo[1].strip(), "krs": []}
            objs.append(cur)
        elif (mk or indented) and cur is not None:
            body = (mk[1] if mk else st).strip()
            owner = ""
            mw = re.search(r"\s*[@＠]\s*([^\s@＠，,;；]+)\s*$", body)
            if mw:
                owner, body = mw[1], body[:mw.start()].strip()
            kr = {"t": body, "owner": owner}
            kr.update(parse_kr(body))
            cur["krs"].append(kr)
        else:
            cur = {"o": st, "krs": []}
            objs.append(cur)
    return meta, objs


def check_okr(objs):
    res = []
    if not objs:
        return [("✘", "没认出目标。一行写一个目标（O1 …），下面用 - 开头写关键结果；跑 sample 看示例")]
    if len(objs) > 5:
        res.append(("⚠", f"一个周期写了 {len(objs)} 个目标，太多了顾不过来，建议 3 个左右、最多 5 个"))
    seen = set()
    for i, o in enumerate(objs, 1):
        name = f"O{i}「{o['o'][:18]}」"
        if o["o"] in seen:
            res.append(("⚠", f"{name} 写了两遍"))
        seen.add(o["o"])
        n = len(o["krs"])
        if n == 0:
            res.append(("✘", f"{name} 没有关键结果。每个目标下写 2～4 个能用数字衡量的结果"))
        elif n == 1:
            res.append(("⚠", f"{name} 只有 1 个关键结果，一个数很容易做歪，建议 2～4 个从不同角度衡量"))
        elif n > 5:
            res.append(("⚠", f"{name} 有 {n} 个关键结果，太多了，留最能说明目标达成的 3～4 个"))
        if re.search(r"\d", o["o"]) and len(re.findall(r"\d+", o["o"])) >= 1 and not re.search(r"20\d\d|Q[1-4]", o["o"]):
            res.append(("·", f"{name} 目标里有数字。目标写方向和想要的变化，数字放到关键结果里"))
        if len(o["o"]) > 40:
            res.append(("·", f"{name} 目标太长，一句话说清楚想要什么变化"))
        if len(o["o"]) <= 12 and (re.fullmatch(rf"(?:{VAGUE})?[一-龥]{{0,4}}(?:{VAGUE})[一-龥]{{0,6}}", o["o"])
                                  or re.search(r"(?:做|干|变|搞)得?(?:更)?(?:好|强|大)|更上一层楼|再创新高|(?:更|越来越)好$", o["o"])):
            res.append(("⚠", f"{name} 目标太空，看不出要做成什么样；写成「让谁、在哪方面、变成什么样」，比如「让小红书成为新客主要来源」"))
        dirs = set()
        for j, k in enumerate(o["krs"], 1):
            kn = f"KR{i}.{j}「{k['t'][:22]}」"
            if k["target"] is None:
                if re.search(TASK, k["t"]) or re.search(BINARY, k["t"]):
                    res.append(("⚠", f"{kn} 是要做的事，不是结果，也没有数字。改成做完以后能看到的变化，比如「上线积分活动」→「参加积分活动的会员达到 500 人」"))
                elif re.search(VAGUE, k["t"]):
                    res.append(("✘", f"{kn} 含糊、没法衡量（{'、'.join(sorted(set(re.findall(VAGUE, k['t']))))}）。写成「某个数从多少到多少」，比如「顾客满意度从 4.2 分提高到 4.6 分」"))
                else:
                    res.append(("✘", f"{kn} 没有数字，季度末没法判断做没做到。写清楚衡量什么、从多少到多少"))
                continue
            if k["start"] is None and k["down"]:
                res.append(("⚠", f"{kn} 是越小越好的数，要写起点（现在是多少），比如「投诉从每月 8 次降到 3 次」，不然进度算不对；Excel 里起点那格要补上"))
            elif k["start"] is None:
                res.append(("·", f"{kn} 只写了目标值，没写起点（现在是多少）。写上起点才看得出进步多少，进度也算得准"))
            if re.search(TASK, k["t"]) and not re.search(r"率|人|元|万|单|%|分|天|次|个|篇|条|粉|客", k["t"]):
                res.append(("·", f"{kn} 看起来像任务清单，确认一下它衡量的是结果"))
            if k["start"] is not None and k["target"] is not None and k["start"] == k["target"]:
                res.append(("⚠", f"{kn} 起点和目标一样"))
            if k["start"] is not None and k["start"] and not k["down"]:
                r = k["target"] / k["start"]
                if r > 10:
                    res.append(("·", f"{kn} 要涨到原来的 {r:.0f} 倍，确认一下是不是写错了，或者能不能做到"))
            if k["owner"]:
                dirs.add(k["owner"])
    nk = sum(len(o["krs"]) for o in objs)
    if nk > 16:
        res.append(("⚠", f"一共 {nk} 个关键结果，一个季度很难都盯住，砍到 12 个以内"))
    order = {"✘": 0, "⚠": 1}
    return sorted(res, key=lambda x: order.get(x[0], 2))


EMPTY = [
    (r"认真负责|兢兢业业|任劳任怨|踏实肯干|尽职尽责|勤勤恳恳|爱岗敬业", "态度类的话谁都能写，换成一件具体的事"),
    (r"圆满完成|顺利完成|较好(?:地)?完成|基本完成|按时完成|出色完成", "写完成了什么、做到多少（数字、时间、比例）"),
    (r"取得(?:了)?(?:一定|较好|显著|明显|良好)(?:的)?(?:成绩|成效|效果|进展)", "写具体成绩，比如「投诉从每月 12 次降到 4 次」"),
    (r"进一步(?:加强|提高|提升|完善)|持续(?:提升|改进|优化)|不断(?:提高|学习|完善)", "改进计划写成具体动作和时间，比如「3 月前学会数据透视表，周报改用它出」"),
    (r"积极配合|密切配合|团结同事|服从(?:领导|公司)?安排|沟通顺畅", "写一次具体的协作：和谁、做了什么、结果怎样"),
    (r"有待(?:提高|加强|改进)|还(?:存在|有)(?:一些|一定的)?(?:不足|差距)", "不足要说清楚是哪件事、为什么、打算怎么改"),
    (r"学到了很多|收获很大|受益匪浅|成长了很多", "写学到的具体本事，以及用它做成了什么"),
]


def check_review(text):
    res = []
    for pat, tip in EMPTY:
        hits = sorted(set(re.findall(pat, text)))
        if hits:
            res.append(("⚠", f"「{'、'.join(hits[:3])}」{tip}"))
    sents = [x.strip() for x in re.split(r"[。！!？?\n；;]", text) if len(x.strip()) >= 12]
    nonum = [x for x in sents if not re.search(r"\d|[一二三四五六七八九十两百千万]+(?:个|次|人|家|项|篇|条|单|天|周|月|元|倍)", x)]
    if sents:
        r = 1 - len(nonum) / len(sents)
        if r < 0.3:
            res.append(("⚠", f"{len(sents)} 句里只有 {len(sents) - len(nonum)} 句有数字。每件工作尽量带上数：做了多少、提高多少、省了多少时间或钱"))
    if not re.search(r"不足|问题|没做到|没有做到|没完成|未完成|教训|失误|改进", text):
        res.append(("·", "没写不足或没做到的。写一两件没做好的事和改法，比只写成绩更可信"))
    if not re.search(r"下(?:一?(?:季度|阶段|年|个月|期))|明年|计划|打算|目标", text):
        res.append(("·", "没写下一阶段的打算，写 2～3 个具体目标"))
    n = len(re.sub(r"\s", "", text))
    if n > 3000:
        res.append(("·", f"共 {n} 字，太长了领导看不完，挑最重要的 3～5 件事写"))
    return res, nonum[:5]


# ---------- 进度 ----------

def num(v):
    if v is None or str(v).strip() == "":
        return None
    try:
        return float(str(v).replace("%", "").replace(",", "").strip())
    except ValueError:
        return None


def progress(start, target, cur, down=False):
    if target is None or cur is None:
        return None
    if start is None and down:
        return 1.0 if cur <= target else 0.0
    s = start if start is not None else 0.0
    if target == s:
        return 1.0 if cur == target else 0.0
    return max(0.0, min(1.0, (cur - s) / (target - s)))


def grade(p):
    if p is None:
        return "没填实际值"
    if p >= 1:
        return "做到了（全部做到时想想是不是定低了）"
    if p >= 0.7:
        return "基本做到"
    if p >= 0.4:
        return "做到一部分"
    return "没做到，写清楚原因"


# ---------- Excel ----------

HEAD = ["编号", "目标 / 关键结果", "负责人", "单位", "起点", "目标值", "当前值", "进度", "信心(1-10)", "备注"]


def write_xlsx(out, meta, objs, issues):
    from openpyxl import Workbook
    from openpyxl.formatting.rule import DataBarRule
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.worksheet.datavalidation import DataValidation
    wb = Workbook()
    ws = wb.active
    ws.title = "OKR"
    title = " ".join(x for x in (meta.get("周期"), meta.get("部门"), meta.get("姓名")) if x) or "OKR"
    ws.append([f"{title} OKR：季度中每周更新「当前值」，进度自动算（0～100%）；「信心」写你觉得季度末能做到的把握，1～10"])
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(HEAD))
    ws["A1"].font = Font(bold=True, size=12)
    ws["A1"].alignment = Alignment(wrap_text=True, vertical="center")
    ws.row_dimensions[1].height = 34
    ws.append(HEAD)
    thin = Side(style="thin", color="999999")
    bd = Border(left=thin, right=thin, top=thin, bottom=thin)
    for c in ws[2]:
        c.font, c.fill = Font(bold=True), PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center", vertical="center")
    r = 3
    orows = []
    ofill = PatternFill("solid", fgColor="E2EFDA")
    for i, o in enumerate(objs, 1):
        orow = r
        orows.append(orow)
        ws.cell(r, 1, f"O{i}")
        ws.cell(r, 2, o["o"])
        r += 1
        for j, k in enumerate(o["krs"], 1):
            ws.cell(r, 1, f"KR{i}.{j}")
            ws.cell(r, 2, k["t"])
            ws.cell(r, 3, k["owner"] or None)
            ws.cell(r, 4, k["unit"] or None)
            if k["target"] is None and (re.search(TASK, k["t"]) or re.search(BINARY, k["t"])):
                k = dict(k, start=0, target=1)
                ws.cell(r, 10, "做完填 1，没做完填 0；最好改成能看出效果的数")
            ws.cell(r, 5, k["start"])
            if k["start"] is None and k["down"]:
                ws.cell(r, 5).fill = PatternFill("solid", fgColor="FFF2CC")
                ws.cell(r, 10, "越小越好：起点填现在的数")
            ws.cell(r, 6, k["target"])
            ws.cell(r, 8, f'=IF(OR(G{r}="",F{r}=""),"",IF(F{r}=N(E{r}),IF(G{r}=F{r},1,0),MAX(0,MIN(1,(G{r}-N(E{r}))/(F{r}-N(E{r}))))))')
            r += 1
        if o["krs"]:
            ws.cell(orow, 8, f'=IFERROR(AVERAGE(H{orow + 1}:H{r - 1}),"")')
        for col in range(1, len(HEAD) + 1):
            ws.cell(orow, col).fill = ofill
            ws.cell(orow, col).font = Font(bold=True)
    ws.cell(r, 1, "合计")
    ws.cell(r, 2, "总进度（各目标进度的平均）")
    if orows:
        ws.cell(r, 8, "=IFERROR(AVERAGE(" + ",".join(f"H{x}" for x in orows) + '),"")')
    for col in range(1, len(HEAD) + 1):
        ws.cell(r, col).font = Font(bold=True)
    last = r
    for rr in range(2, last + 1):
        for col in range(1, len(HEAD) + 1):
            c = ws.cell(rr, col)
            c.border = bd
            if rr > 2:
                c.alignment = Alignment(wrap_text=col in (2, 10), vertical="center", horizontal="left" if col in (2, 10) else "center")
        if rr > 2:
            ws.cell(rr, 8).number_format = "0%"
    ws.conditional_formatting.add(f"H3:H{last}", DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1, color="70AD47"))
    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="10", allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(f"I3:I{last}")
    for col, w in zip("ABCDEFGHIJ", [8, 46, 10, 6, 9, 9, 9, 9, 10, 24]):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "C3"
    s2 = wb.create_sheet("检查")
    s2.append(["级别", "问题和改法"])
    for lv, m in issues or [("✔", "没发现明显的问题")]:
        s2.append([lv, m])
    s2.column_dimensions["B"].width = 100
    s3 = wb.create_sheet("怎么填")
    for x in ["每周（或每两周）更新一次「当前值」，进度会自动算；O 的进度是它下面 KR 的平均。",
              "数值越小越好的（比如投诉次数、交付天数），起点写现在的数，目标值写更小的数，进度一样会算对。",
              "只能「做了 / 没做」的 KR，目标值写 1，做完当前值写 1。尽量少用，改成能看出效果的数。",
              "百分比的单位写 %，起点、目标值、当前值都写数字本身（25% 写 25）。",
              "OKR 定的是有挑战的目标，季度末做到 60%～70% 就算不错；每项都 100% 说明定得保守。公司把 OKR 和考核挂钩的，按公司规定。",
              "季度末用 review 命令出复盘自评 Word。"]:
        s3.append([x])
    s3.column_dimensions["A"].width = 110
    wb.save(str(out))


def read_xlsx(f):
    from openpyxl import load_workbook
    wb = load_workbook(str(f), data_only=False)
    ws = wb["OKR"] if "OKR" in wb.sheetnames else wb.active
    hr = None
    for r in range(1, min(ws.max_row, 10) + 1):
        if str(ws.cell(r, 1).value or "").strip() == "编号":
            hr = r
            break
    if not hr:
        raise hk.UserError(f"{f.name} 里没找到「编号」表头，用 draft 出的 OKR 表")
    col = {str(ws.cell(hr, j).value or "").strip(): j for j in range(1, ws.max_column + 1)}
    for k in ("目标 / 关键结果", "起点", "目标值", "当前值"):
        if k not in col:
            raise hk.UserError(f"{f.name} 表头里缺「{k}」这一列")
    meta = {}
    t = str(ws.cell(1, 1).value or "")
    m = re.match(r"(.+?) OKR", t)
    if m and m[1] != "OKR":
        meta["标题"] = m[1]
    objs, cur = [], None
    for r in range(hr + 1, ws.max_row + 1):
        code = str(ws.cell(r, 1).value or "").strip()
        text = str(ws.cell(r, col["目标 / 关键结果"]).value or "").strip()
        if not code or code == "合计":
            continue
        g = lambda k: ws.cell(r, col[k]).value if k in col else None
        if re.match(r"O\d", code, re.I):
            cur = {"o": text, "krs": [], "code": code}
            objs.append(cur)
        elif re.match(r"KR", code, re.I) and cur is not None:
            k = {"t": text, "code": code, "owner": str(g("负责人") or ""), "unit": str(g("单位") or ""),
                 "start": num(g("起点")), "target": num(g("目标值")), "cur": num(g("当前值")),
                 "conf": num(g("信心(1-10)")), "note": str(g("备注") or "")}
            k["down"] = (k["target"] < k["start"]) if k["start"] is not None and k["target"] is not None else parse_kr(text)["down"]
            cur["krs"].append(k)
    if not objs:
        raise hk.UserError(f"{f.name} 里没有目标（编号 O1、O2…）")
    for o in objs:
        ps = [progress(k["start"], k["target"], k["cur"], k["down"]) for k in o["krs"]]
        for k, p in zip(o["krs"], ps):
            k["p"] = p
        got = [p for p in ps if p is not None]
        o["p"] = sum(got) / len(got) if got else None
    return meta, objs


# ---------- Word ----------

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

    def p(self, text="", size=11, font="宋体", bold=False, center=False, before=0, after=2, color=None):
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.shared import Pt
        q = self.d.add_paragraph()
        f = q.paragraph_format
        f.line_spacing = 1.4
        f.space_before, f.space_after = Pt(before), Pt(after)
        if center:
            q.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if text:
            self.run(q, text, size, font, bold, color)
        return q

    def hint(self, text):
        return self.p(text, 10, color=(120, 120, 120))

    def blank(self, n=3):
        for _ in range(n):
            self.p()

    def h(self, text, size=13):
        q = self.p(text, size, "黑体", True, before=10, after=4)
        q.paragraph_format.keep_with_next = True
        return q

    def table(self, head, rows, widths, size=10, row_h=None):
        from docx.shared import Cm
        allr = ([head] if head else []) + rows
        t = self.d.add_table(rows=len(allr), cols=len(widths))
        t.style = "Table Grid"
        t.autofit = False
        for i, r in enumerate(allr):
            hd = bool(head) and i == 0
            if row_h and not hd:
                t.rows[i].height = Cm(row_h)
            for j, v in enumerate(r):
                c = t.cell(i, j)
                c.width = Cm(widths[j])
                c.paragraphs[0].text = ""
                self.run(c.paragraphs[0], "" if v is None else str(v), size, "黑体" if hd else "宋体", hd)
        for j, w in enumerate(widths):
            t.columns[j].width = Cm(w)
        self.p()
        return t

    def save(self, out):
        self.d.save(str(out))


def fmt(v, unit=""):
    if v is None:
        return ""
    s = f"{v:,.0f}" if abs(v) >= 1000 and v == int(v) else f"{v:g}"
    return s + (unit if unit == "%" else "")


def pct(p):
    return "—" if p is None else f"{p * 100:.0f}%"


def review_doc(out, meta, objs, a):
    d = Doc()
    period = a.period or meta.get("标题") or ""
    d.p(f"{period} OKR 复盘和自评".strip(), 18, "黑体", True, center=True, after=6)
    d.p(f"姓名：{a.name or '＿＿＿＿'}　　部门：{a.dept or '＿＿＿＿'}　　填写日期：＿＿＿＿", center=True, after=8)
    d.h("一、完成情况")
    got = [o["p"] for o in objs if o["p"] is not None]
    tot = sum(got) / len(got) if got else None
    d.p(f"总进度 {pct(tot)}（各目标的平均）。OKR 定的是有挑战的目标，做到 60%～70% 就算不错；每项都做到 100%，下次可以定高一点。", 10.5)
    for i, o in enumerate(objs, 1):
        d.p(f"O{i}　{o['o']}　（完成 {pct(o['p'])}，{grade(o['p'])}）", 11, "黑体", True, before=6)
        rows = [[k["code"], k["t"], fmt(k["start"], k["unit"]), fmt(k["target"], k["unit"]), fmt(k["cur"], k["unit"]), pct(k["p"])] for k in o["krs"]]
        d.table(["编号", "关键结果", "起点", "目标", "实际", "完成"], rows, [1.4, 7.6, 1.8, 1.8, 1.8, 1.8])
    good = [k for o in objs for k in o["krs"] if k["p"] is not None and k["p"] >= 0.7]
    bad = [k for o in objs for k in o["krs"] if k["p"] is not None and k["p"] < 0.7]
    nofill = [k for o in objs for k in o["krs"] if k["p"] is None]
    d.h("二、做得好的")
    d.hint("每条写：做了哪几件具体的事让它做到的，哪件最管用。写事实和数字，不写「认真负责」。")
    for k in good:
        d.p(f"{k['code']} {k['t']}（{pct(k['p'])}）：", bold=True)
        d.blank(2)
    if not good:
        d.blank(3)
    d.h("三、没做到的和原因")
    d.hint("分清自己能控制的（方法、时间安排）和不能控制的（市场、别的部门）；写下次具体怎么做。")
    for k in bad:
        d.p(f"{k['code']} {k['t']}（{pct(k['p'])}）：原因 ——", bold=True)
        d.blank(2)
    if nofill:
        d.hint("还没填实际值的：" + "、".join(k["code"] for k in nofill) + "，在 Excel 里补上再出一次。")
    if not bad:
        d.blank(3)
    d.h("四、学到的")
    d.hint("学会了什么新方法、新工具，哪个做法下次还要用。")
    d.blank(3)
    d.h("五、下季度打算")
    d.table(["继续做（有效的）", "不再做（没用的）", "新开始（要试的）"], [["", "", ""]], [5.4, 5.4, 5.4], row_h=3)
    d.hint("下季度的 OKR 照这个格式写成文字，再用 draft 出表：一行一个目标，下面 - 开头写 2～4 个关键结果。")
    d.h("六、需要的支持")
    d.blank(2)
    d.p("本人签字：＿＿＿＿＿＿　　上级意见：＿＿＿＿＿＿＿＿＿＿　　日期：＿＿＿＿", before=10)
    d.save(out)
    return tot


def selfeval_doc(out, a):
    d = Doc()
    d.p(f"{a.period or ''} 绩效自评表".strip(), 18, "黑体", True, center=True, after=8)
    d.table(None, [["姓名", a.name or "", "部门", a.dept or ""], ["岗位", a.role or "", "考核期间", a.period or ""], ["直接上级", "", "填写日期", ""]],
            [2.4, 5.7, 2.4, 5.7], 10.5, row_h=0.8)
    d.h("一、主要工作和结果")
    d.hint("挑最重要的 3～6 件。「实际结果」写数字：做了多少、提高多少、省了多少时间或钱。下面第一行是写法示例，填的时候删掉。")
    rows = [["例", "门店小红书账号", "粉丝到 5000", "粉丝 2000→6200，带来到店新客 260 人", "5"]] + [[str(i), "", "", "", ""] for i in range(1, 6)]
    t = d.table(["序号", "工作事项", "目标 / 要求", "实际结果（写数字）", "自评(1～5)"], rows, [1.2, 3.8, 3.4, 5.6, 2.2], row_h=1.1)
    from docx.shared import RGBColor
    for c in t.rows[1].cells:
        for r in c.paragraphs[0].runs:
            r.font.color.rgb = RGBColor(140, 140, 140)
    d.h("二、做得最好的一两件事")
    d.hint("按这个顺序写：当时什么情况、要解决什么 → 我具体做了什么（不是团队） → 结果怎样（数字） → 别人怎么评价。")
    d.blank(4)
    d.h("三、没做好的和改法")
    d.hint("写一两件具体的事：哪里没做好、为什么、下次怎么做。只写成绩、不写不足，反而不可信。")
    d.blank(3)
    d.h("四、能力自评（1 很欠缺 ～ 5 很突出）")
    dims = ["专业能力", "工作效率", "质量和细心", "沟通协作", "主动性", "学习成长"]
    d.table(["能力", "1", "2", "3", "4", "5", "举一个例子"], [[x, "□", "□", "□", "□", "□", ""] for x in dims],
            [2.8, 0.9, 0.9, 0.9, 0.9, 0.9, 8.9], row_h=0.9)
    d.h("五、下阶段目标")
    d.hint("写 2～3 个，每个配一个能衡量的数，比如「把月度报表从 3 天缩短到 1 天出完」。也可以写成 OKR，用 draft 出表。")
    d.blank(3)
    d.h("六、需要的支持和培训")
    d.blank(2)
    d.h("上级评语")
    d.blank(3)
    d.p("本人签字：＿＿＿＿＿＿　日期：＿＿＿＿　　　上级签字：＿＿＿＿＿＿　日期：＿＿＿＿", before=8)
    d.save(out)


# ---------- 命令 ----------

def get_text(a, exts=(".txt", ".md", ".docx")):
    if getattr(a, "text", None):
        return a.text.replace("\\n", "\n"), "粘贴的文字"
    if not a.file:
        raise hk.UserError("给一个文件（txt / md / Word），或者用 --text 粘贴")
    f = hk.need_file(a.file, *exts)
    return hk.read_text(f), f.name


def show(res):
    for lv, m in res:
        print(f"{lv} {m}")


def cmd_sample(a):
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "OKR示例.txt")
    out.write_text(SAMPLE, encoding="utf-8")
    print(SAMPLE)
    print(f"示例：{out}\n照这个格式写好后：draft {out.name}")
    return 0


def cmd_draft(a):
    text, name = get_text(a)
    meta, objs = parse_okr(text)
    for k in ("周期", "姓名", "部门"):
        if getattr(a, {"周期": "period", "姓名": "name", "部门": "dept"}[k], None):
            meta[k] = getattr(a, {"周期": "period", "姓名": "name", "部门": "dept"}[k])
    if not objs or not any(o["krs"] for o in objs):
        raise hk.UserError("没认出目标和关键结果。一行写一个目标（O1 …），下面用 - 开头写关键结果；跑 sample 看示例")
    issues = check_okr(objs)
    out = Path(a.out).expanduser().with_suffix(".xlsx") if a.out else Path.cwd() / ("OKR_" + (meta.get("周期") or "本期").replace(" ", "") + ".xlsx")
    out = hk.new_path(out)
    write_xlsx(out, meta, objs, issues)
    for i, o in enumerate(objs, 1):
        print(f"O{i} {o['o']}")
        for j, k in enumerate(o["krs"], 1):
            nums = "" if k["target"] is None else f"　[{fmt(k['start'], k['unit']) or '?'} → {fmt(k['target'], k['unit'])}{'，越小越好' if k['down'] else ''}]"
            print(f"   KR{i}.{j} {k['t']}{nums}")
    print(f"\nOKR 表（带进度公式）：{out}")
    if issues:
        print(f"\n检查（也写在表里「检查」页）：")
        show(issues)
    else:
        print("检查：没发现明显的问题。")
    print("\n[起点 → 目标] 是从文字里认出来的数，不对就在 Excel 里直接改。季度中更新「当前值」，季度末：review 表格.xlsx")
    return 0


def cmd_check(a):
    if a.file and a.file.lower().endswith(".xlsx"):
        _, objs = read_xlsx(hk.need_file(a.file, ".xlsx"))
        for o in objs:
            for k in o["krs"]:
                k.update({kk: v for kk, v in parse_kr(k["t"]).items() if k.get(kk) is None})
        kind, name = "okr", Path(a.file).name
    else:
        text, name = get_text(a)
        meta, objs = parse_okr(text)
        kind = a.kind or ("okr" if sum(len(o["krs"]) for o in objs) >= 2 and len(objs) <= 12 else "review")
    print(f"检查 {name}（按{'OKR' if kind == 'okr' else '绩效自评、工作总结'}查）：")
    if kind == "okr":
        res = check_okr(objs)
        show(res or [("✔", "没发现明显的问题")])
    else:
        res, nonum = check_review(text)
        show(res or [("✔", "没发现明显的空话")])
        if nonum and any(lv == "⚠" for lv, _ in res):
            print("\n没有数字的句子（挑几句）：")
            for x in nonum:
                print("  · " + x[:60])
    print("\n" + DISCLAIM)
    return 0


def cmd_review(a):
    f = hk.need_file(a.file, ".xlsx")
    meta, objs = read_xlsx(f)
    n_fill = sum(1 for o in objs for k in o["krs"] if k["cur"] is not None)
    if not n_fill:
        print("⚠ 表里还没有填「当前值」，出的是空的复盘表；填上实际值再跑一次能自动算完成度")
    out = hk.new_path(Path(a.out).expanduser().with_suffix(".docx") if a.out else f.with_name(f.stem + "_复盘自评.docx"))
    tot = review_doc(out, meta, objs, a)
    for i, o in enumerate(objs, 1):
        print(f"O{i} {o['o']}：{pct(o['p'])}，{grade(o['p'])}")
        for k in o["krs"]:
            print(f"   {k['code']} {k['t'][:30]}：{fmt(k['start'], k['unit']) or '—'} → {fmt(k['target'], k['unit'])}，实际 {fmt(k['cur'], k['unit']) or '没填'}，{pct(k['p'])}")
    print(f"\n总进度 {pct(tot)}。复盘自评 Word：{out}")
    print("Word 里「做得好的」「没做到的」已经按完成度分好，照提示补上具体做了什么。")
    return 0


def cmd_selfeval(a):
    out = hk.new_path(Path(a.out).expanduser().with_suffix(".docx") if a.out else Path.cwd() / f"绩效自评表{('_' + a.name) if a.name else ''}.docx")
    selfeval_doc(out, a)
    print(f"绩效自评表 Word：{out}")
    print("写完可以用 check 自评.docx 查一遍空话和没数字的句子。")
    return 0


def doctor():
    import docx
    import openpyxl
    print(f"Python {sys.version.split()[0]}，python-docx {getattr(docx, '__version__', '?')}，openpyxl {openpyxl.__version__}")
    print("这个技能在本机运行，不联网、不用 Key。\n结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="okr.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("sample", help="出一份 OKR 写法示例")
    c.add_argument("--out")
    c = s.add_parser("draft", help="文字写的 OKR → 带进度公式的 Excel，并检查")
    c.add_argument("file", nargs="?")
    c.add_argument("--text")
    for x in ("period", "name", "dept"):
        c.add_argument("--" + x)
    c.add_argument("--out")
    c = s.add_parser("check", help="检查 OKR 或绩效自评、工作总结")
    c.add_argument("file", nargs="?")
    c.add_argument("--text")
    c.add_argument("--kind", choices=["okr", "review"])
    c = s.add_parser("review", help="按 Excel 里的实际值算完成度，出复盘自评 Word")
    c.add_argument("file")
    for x in ("period", "name", "dept", "out"):
        c.add_argument("--" + x)
    c = s.add_parser("selfeval", help="出绩效自评表 Word（没有 OKR 的用）")
    for x in ("period", "name", "dept", "role", "out"):
        c.add_argument("--" + x)
    return hk.run(p, {"sample": cmd_sample, "draft": cmd_draft, "check": cmd_check, "review": cmd_review,
                      "selfeval": cmd_selfeval}, argv)


if __name__ == "__main__":
    sys.exit(main())
