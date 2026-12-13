"""规章制度·员工手册：按公司情况出员工手册 Word（带意见征集表、讨论记录、公示通知、签收确认书）；单独出公示、签收模板；检查现有制度里押金、罚款、试用期过长、不缴社保等违法条款。本机运行，不联网。不是律师意见。"""
from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import sys
from pathlib import Path

import hk_route as hk
from rh_tpl import B, FIELDS, INDUSTRY, LAWS, TIPS, annexes, chapters, cn_no

DISCLAIM = "模板和检查只作参考，不是律师意见；各地规定不同，拿不准的问当地人社部门（12333）或找律师看一遍。"
CHECKLIST_TITLE = "发布前核对（打印前删掉这一页）"


def to_date(s, what="日期"):
    if s is None or str(s).strip() == "":
        return None
    t = str(s).strip()
    if t in ("今天", "today"):
        return dt.date.today()
    m = re.fullmatch(r"(\d{4})\s*[-/.年]\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})\s*日?", t) or re.fullmatch(r"(\d{4})(\d{2})(\d{2})", t)
    if not m:
        raise hk.UserError(f"{what}「{s}」看不懂，写成 2027-01-01 这样")
    try:
        return dt.date(int(m[1]), int(m[2]), int(m[3]))
    except ValueError:
        raise hk.UserError(f"{what}「{s}」不是有效的日子") from None


def ds(d):
    return f"{d.year} 年 {d.month} 月 {d.day} 日"


class Ctx:
    def __init__(self, data):
        self.f = data

    def has(self, k):
        return bool(str(self.f.get(k, "") or "").strip())

    def v(self, k, default=B):
        return str(self.f[k]).strip() if self.has(k) else default

    def d(self, k, blank="　　　　年　　月　　日"):
        x = to_date(self.f.get(k), k)
        return ds(x) if x else blank

    def items(self, k):
        return [x.strip() for x in re.split(r"[、，,；;\n]", self.v(k, "")) if x.strip()]

    def industry(self):
        t = self.v("行业", "办公室")
        return next((v for k, v in INDUSTRY.items() if k in t), "办公室")


def read_data(a):
    data = {}
    if getattr(a, "data", None):
        f = hk.need_file(a.data, ".txt", ".json", ".md")
        if f.suffix.lower() == ".json":
            try:
                data.update({str(k).strip(): str(v) for k, v in json.loads(f.read_text(encoding="utf-8")).items() if v not in (None, "")})
            except json.JSONDecodeError as e:
                raise hk.UserError(f"{f.name} 不是有效的 JSON：{e}") from None
        else:
            for line in f.read_text(encoding="utf-8-sig").splitlines():
                line = line.strip()
                if not line or line.startswith("#"):
                    continue
                m = re.match(r"([^：:=]+)[：:=](.*)", line)
                if m and m[2].strip():
                    data[m[1].strip()] = m[2].strip()
    for x in getattr(a, "set", None) or []:
        m = re.match(r"([^：:=]+)[：:=](.*)", x)
        if not m:
            raise hk.UserError(f"「{x}」看不懂，写成 名称=内容，比如 公司名=某某餐饮店")
        data[m[1].strip()] = m[2].strip()
    known = {k for k, *_ in FIELDS}
    bad = [k for k in data if k not in known]
    if bad:
        raise hk.UserError(f"不认识的名称：{'、'.join(bad)}。跑 fields 看能填哪些")
    return data


def validate(c):
    out = []
    try:
        p = float(c.v("试用期工资", "80").rstrip("%％"))
        if p < 80:
            out.append(("✘", f"试用期工资写的是转正工资的 {p:g}%，法定不低于 80%（劳动合同法第二十条），已经照写，请改"))
        elif p > 100:
            out.append(("⚠", f"试用期工资 {p:g}% 超过 100%，核对一下"))
    except ValueError:
        out.append(("⚠", "试用期工资要写一个数字，比如 80"))
    try:
        dd = int(c.v("发薪日", "15"))
        if not 1 <= dd <= 31:
            raise ValueError
        if dd > 28:
            out.append(("⚠", f"发薪日 {dd} 号有的月份没有，建议写 28 号以前"))
    except ValueError:
        out.append(("⚠", "发薪日写 1～31 的数字"))
    m = re.search(r"(\d+)\s*个?(?:工作日|天|日)", c.v("旷工解除", ""))
    if m and int(m[1]) < 3 and "累计" not in c.v("旷工解除", "")[:m.start()]:
        out.append(("⚠", f"「{c.v('旷工解除')}」就算严重违纪偏严，仲裁时可能被认为不合理，一般写连续 3 天以上"))
    gs = c.v("工时制", "标准工时")
    if not re.search(r"标准|综合|不定时", gs):
        out.append(("⚠", f"工时制「{gs}」看不懂，写 标准工时 / 综合工时 / 不定时"))
    elif "标准" not in gs:
        out.append(("⚠", f"{gs}工作制要先报当地人社部门审批，批下来之前按标准工时算加班"))
    t = c.v("上班时间", "")
    m = re.match(r"(\d{1,2})[:：](\d{2})\D+(\d{1,2})[:：](\d{2})", t)
    m2 = re.match(r"(\d{1,2})[:：](\d{2})\D+(\d{1,2})[:：](\d{2})", c.v("午休", ""))
    if m and c.industry() not in ("门店", "餐饮"):
        h = (int(m[3]) * 60 + int(m[4]) - int(m[1]) * 60 - int(m[2])) / 60
        if m2:
            h -= (int(m2[3]) * 60 + int(m2[4]) - int(m2[1]) * 60 - int(m2[2])) / 60
        if h > 8.01:
            out.append(("⚠", f"按上班时间和午休算每天工作 {h:g} 小时，超过 8 小时的部分是加班，要付加班费"))
    if re.search(r"单休|周一至周六|六天|大小周", c.v("工作日", "")):
        out.append(("⚠", f"「{c.v('工作日')}」每周超过 40 小时，多出来的要算加班费；可以改成排班并保证每周至少休一天、工时不超标"))
    return out


# ---------- Word ----------

def _run(p, text, size=12, font="宋体", bold=False):
    from docx.oxml.ns import qn
    from docx.shared import Pt
    r = p.add_run(text)
    r.font.name = "Times New Roman"
    r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), font)
    r.font.size = Pt(size)
    r.bold = bold
    return r


def render(blocks, out, notes=None, size=12):
    from docx import Document
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt
    doc = Document()
    s = doc.sections[0]
    s.page_width, s.page_height = Cm(21), Cm(29.7)
    s.top_margin = s.bottom_margin = Cm(2.54)
    s.left_margin = s.right_margin = Cm(2.8)
    # 页脚页码
    fp = s.footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for kind, txt in (("begin", None), (None, "PAGE"), ("end", None)):
        r = fp.add_run()
        if kind:
            e = OxmlElement("w:fldChar")
            e.set(qn("w:fldCharType"), kind)
        else:
            e = OxmlElement("w:instrText")
            e.set(qn("xml:space"), "preserve")
            e.text = txt
        r._r.append(e)

    brk = [False]

    def para(text="", align=None, indent=True, sz=size, font="宋体", bold=False, before=0, after=0, left=None):
        q = doc.add_paragraph()
        pf = q.paragraph_format
        if brk[0]:
            pf.page_break_before = True
            brk[0] = False
        pf.line_spacing = 1.5
        pf.space_before, pf.space_after = Pt(before), Pt(after)
        if indent:
            pf.first_line_indent = Pt(sz * 2)
        if left is not None:
            pf.left_indent = left
        if align is not None:
            pf.alignment = align
        if text:
            _run(q, text, sz, font, bold)
        return q

    n_art = 0
    for bi, b in enumerate(blocks):
        k = b[0]
        if k == "title":
            para(b[1], WD_ALIGN_PARAGRAPH.CENTER, False, 24, "黑体", True, before=120, after=24)
        elif k == "cover":
            for t in b[1]:
                para(t, WD_ALIGN_PARAGRAPH.CENTER, False, 15, "宋体", before=6)
        elif k == "title2":
            para(b[1], WD_ALIGN_PARAGRAPH.CENTER, False, 15, "黑体", True, after=6)
        elif k == "ch":
            para(b[1], WD_ALIGN_PARAGRAPH.CENTER, False, 14, "黑体", True, before=12, after=6).paragraph_format.keep_with_next = True
        elif k == "art":
            n_art += 1
            q = para()
            q.paragraph_format.keep_with_next = b[1].endswith("：")
            _run(q, f"第{cn_no(n_art)}条　", size, "黑体", True)
            _run(q, b[1], size)
        elif k == "item":
            para(b[1])
        elif k == "p":
            para(b[1])
        elif k == "p0":
            para(b[1], indent=False)
        elif k == "lines":
            for _ in range(b[1]):
                para("＿" * 34, indent=False)
        elif k == "sign":
            for i, t in enumerate(b[1]):
                para(t, indent=False, left=Cm(8.5), before=24 if i == 0 else 0)
        elif k == "table":
            head, rows = b[1], b[2]
            t = doc.add_table(rows=len(rows) + 1, cols=len(head))
            t.style = "Table Grid"
            t.alignment = WD_TABLE_ALIGNMENT.CENTER
            for i, r in enumerate([head] + rows):
                for j, v in enumerate(r):
                    cell = t.cell(i, j)
                    cell.paragraphs[0].text = ""
                    _run(cell.paragraphs[0], str(v), 11, "黑体" if i == 0 else "宋体", i == 0)
                    cell.paragraphs[0].paragraph_format.line_spacing = 1.8
            if bi + 1 < len(blocks) and blocks[bi + 1][0] != "break":
                para()
        elif k == "break":
            brk[0] = True
    if notes:
        brk[0] = True
        para(CHECKLIST_TITLE, WD_ALIGN_PARAGRAPH.CENTER, False, 15, "黑体", True, after=6)
        for t in notes:
            para(t, indent=False, sz=11)
    doc.save(str(out))
    return out


def handbook_blocks(c, name, skip=()):
    co = c.v("公司名")
    blocks = [("title", f"{co}\n{name}"),
              ("cover", [f"（{c.d('生效日', blank='　　　　年　　月　　日')}起施行）", "", "员工姓名：＿＿＿＿＿＿　　签收日期：＿＿＿＿＿＿"]),
              ("break",)]
    chs = [(t, body) for t, body in chapters(c) if t not in skip]
    for i, (t, body) in enumerate(chs, 1):
        blocks.append(("ch", f"第{cn_no(i)}章　{t}"))
        blocks += body
    blocks += annexes(co, name, c.v("人事", "人事部门"), c.d("生效日", blank=f"{B}年{B}月{B}日"))
    return blocks, [t for t, _ in chs]


# ---------- 命令 ----------

def cmd_fields(a):
    if a.out:
        out = hk.new_path(Path(a.out).expanduser().with_suffix(".txt"))
        lines = ["# 员工手册填写单：冒号后面填内容，不知道的空着就用默认写法。带 * 的必填。", ""]
        for k, need, hint, default in FIELDS:
            if hint or default:
                lines.append(f"# {'* ' if need else ''}{hint}{'（不填就写：' + default + '）' if default else ''}")
            lines.append(f"{k}：")
        out.write_text("\n".join(lines) + "\n", encoding="utf-8")
        print(f"填写单：{out}\n填好后：draft --data {out}")
        return 0
    print("员工手册要填的（* 必填，其余不填用默认写法）：")
    for k, need, hint, default in FIELDS:
        extra = "；".join(x for x in (hint, f"默认 {default}" if default else "") if x)
        print(f"  {'*' if need else ' '} {k}" + (f"：{extra}" if extra else ""))
    print("\n手册的章：总则、招聘与入职、试用期、工作时间与考勤、假期、工资、"
          "岗位规范（办公规范 / 门店工作规范 / 安全生产，按行业）、保密与廉洁、奖励与违纪处理、离职与交接、附则；"
          "后面附意见征集表、讨论会议记录、公示通知、签收确认书、签收登记表。")
    print("写法：draft --set 公司名=某某餐饮店 行业=餐饮 城市=杭州 …，或者 --data 填写单.txt；--skip 保密与廉洁 去掉某一章")
    return 0


def cmd_draft(a):
    data = read_data(a)
    if not str(data.get("公司名", "")).strip():
        raise hk.UserError("至少要写公司名：draft --set 公司名=某某有限公司（跑 fields 看还能填什么）")
    defaults = [f"{k}={d}" for k, _, _, d in FIELDS if d and not str(data.get(k, "")).strip()]
    for k, _, _, d in FIELDS:
        if d and not str(data.get(k, "")).strip():
            data[k] = d
    c = Ctx(data)
    skip = set(a.skip or [])
    blocks, used = handbook_blocks(c, a.name, skip)
    bad = skip - set(t for t, _ in chapters(c))
    probs = validate(c)
    out = hk.new_path(Path(a.out).expanduser().with_suffix(".docx") if a.out else Path.cwd() / f"{a.name}_{c.v('公司名')}.docx")
    notes = [f"□ {'要改：' if lv == '✘' else '留意：'}{t}" for lv, t in probs]
    blank = [k for k in ("城市", "生效日") if not c.has(k)]
    if blank:
        notes.append(f"□ 还没填：{'、'.join(blank)}。Word 里留了空，或者写的是「本市」，发布前补上。")
    notes += ["□ " + t for t in TIPS]
    notes += ["□ 手册里的工资、工时、假期不能低于劳动合同和当地规定；和劳动合同对不上的，以对员工有利的为准。",
              "□ 违纪条款写得太严（比如迟到一次就开除），仲裁时可能被认定不合理，宁可分级处理。",
              "· " + DISCLAIM]
    render(blocks, out, notes)
    print(f"员工手册：{out}")
    print(f"共 {len(used)} 章：{'、'.join(used)}；后面 5 个附件：意见征集表、讨论会议记录、公示通知、签收确认书、签收登记表。")
    if bad:
        print(f"⚠ 没有这些章，没去掉：{'、'.join(bad)}")
    if defaults:
        print("用了默认写法：" + "，".join(defaults))
    for lv, t in probs:
        print(f"{lv} {t}")
    if blank:
        print(f"还没填：{'、'.join(blank)}")
    print(f"最后一页是发布前核对清单，打印前删掉。\n" + DISCLAIM)
    return 0


def cmd_forms(a):
    co = a.company or B * 2
    eff = ds(to_date(a.date, "施行日期")) if a.date else f"{B}年{B}月{B}日"
    blocks = annexes(co, a.name, a.hr or "人事部门", eff, a.days)[1:]
    blocks = [(b[0], b[1].replace("附件一　", "").replace("附件二　", "").replace("附件三　", "").replace("附件四　", "").replace("附件五　", ""), *b[2:])
              if b[0] == "title2" else b for b in blocks]
    out = hk.new_path(Path(a.out).expanduser().with_suffix(".docx") if a.out else Path.cwd() / f"{a.name}_公示签收.docx")
    render(blocks, out)
    print(f"《{a.name}》的民主程序和公示、签收表：{out}")
    print("里面有：意见征集表、讨论会议记录（带签到）、公示通知、签收确认书、签收登记表。")
    print("顺序：发征求意见稿 → 收意见 → 开会讨论 → 定稿 → 张贴或群发通知并留证 → 每人签收。")
    return 0


# 检查：(正则, 级别, 说明)；前后有「不得、禁止」等否定词的跳过
NEG = r"不得|不会|不能|禁止|不允许|不再|无权|严禁|不收取|不向|不扣押|不予以|不以|不对"
RISK = [
    (r"(押金|保证金|风险金|抵押金|服装费|工衣费|培训费)[^。；，\n]{0,12}(收取|缴纳|交纳|上交|交|扣)|(收取|缴纳|交纳|交|扣)[^。；\n]{0,8}(押金|保证金|风险金|服装费|工衣费)", "✘",
     "公司不能以任何名义向员工收押金、保证金、服装费等，违反的劳动部门责令退还，并按每人 500～2000 元罚款（劳动合同法第九条、第八十四条）。改法：删掉；工作服、工具由公司配发，离职交还"),
    (r"(扣押|保管|上交|交由公司保管)[^。；\n]{0,8}(身份证|毕业证|学位证|证件|资格证)|(身份证|毕业证|学位证|证件|资格证)(原件)?[^。；\n]{0,4}(交由?公司|上交|由公司|押在|扣押|保管)", "✘",
     "不能扣押员工的身份证和其他证件（劳动合同法第九条）。改法：只查验、复印"),
    (r"罚款|罚金|处以[^。；\n]{0,6}\d+\s*元|罚\s*\d+\s*元|罚[一二三四五六七八九十百千两]+[十百千]?元", "✘",
     "法律没有赋予公司罚款权（《企业职工奖惩条例》2008 年已废止），罚款条款仲裁、诉讼时一般不被支持，还可能被认定克扣工资。改法：改成口头警告、书面警告，或者和绩效考核、奖金挂钩"),
    (r"(迟到|早退|未打卡|漏打卡|忘记打卡|请假)[^。；\n]{0,15}扣(款|除)?\s*\d+\s*元|扣\s*\d+\s*元", "⚠",
     "按次扣固定金额，容易被认定为变相罚款、克扣工资。改法：迟到按实际缺勤时间扣工资，或者计入考核、扣减考勤奖（奖金规则要事先写清楚）"),
    (r"试用期满?后?(再|才)?(签订?|订立)[^。；\n]{0,6}(劳动)?合同|试用期[^。；\n]{0,8}不(签|订立)[^。；\n]{0,4}合同", "✘",
     "试用期包含在劳动合同期限内，要自用工之日起一个月内签书面合同，超过一个月不签要付双倍工资（劳动合同法第十条、第十九条、第八十二条）"),
    (r"试用期[^。；\n]{0,12}不(缴|交|买|购买|上|办理)[^。；\n]{0,4}(社保|社会保险|五险)|转正后?[^。；\n]{0,4}(再|才|开始)?(缴纳|缴|交|购买|买|上)[^。；\n]{0,4}(社保|社会保险|五险)", "✘",
     "社保从用工之日起就要缴，试用期也一样（社会保险法第五十八条）"),
    (r"(自愿|主动)?放弃[^。；\n]{0,6}(社保|社会保险|五险|公积金)|不(缴纳|缴|交|购买|买)[^。；\n]{0,4}(社保|社会保险|五险)|社保补贴[^。；\n]{0,10}(代替|替代|折现)", "✘",
     "缴社保是法定义务，员工签了「自愿放弃」也不能免除公司责任，员工还可以以此为由解除合同并要经济补偿（社会保险法第五十八条、劳动合同法第三十八条）"),
    (r"延长试用期|试用期[^。；\n]{0,6}(延长|延期|再试用)", "⚠",
     "同一员工只能约定一次试用期；延长后总时长超过法定上限的，超出部分无效（劳动合同法第十九条）"),
    (r"(加班|延长工作时间)[^。；\n]{0,12}不(计|支付|发|给)[^。；\n]{0,4}?(加班费|加班工资|报酬|工资)|无加班费|(工资|薪资|底薪)[^。；\n]{0,8}(已)?包含[^。；\n]{0,4}加班|自愿加班[^。；\n]{0,8}不", "✘",
     "安排加班就要付加班费：工作日 150%、休息日 200%（不能补休时）、法定节假日 300%（劳动法第四十四条）。「工资已含加班费」要在合同里写清楚基数和加班时长，否则不被认可。改法：写清楚加班审批，未经批准的不算加班"),
    (r"单休|大小周|每周工作\s*6\s*天|每周工作六天|996|每天工作\s*(9|10|11|12|十|十一|十二)\s*(个)?小时", "⚠",
     "每天超过 8 小时、每周超过 40 小时的部分算加班，要付加班费；每月加班不超过 36 小时（劳动法第三十六条、第四十一条）"),
    (r"年假[^。；\n]{0,12}(作废|清零|不予补偿|不补偿|视为放弃|过期)|未休[^。；\n]{0,8}(作废|清零|视为放弃)", "⚠",
     "公司没有安排员工休年假的，未休天数要按日工资的 300% 补偿；只有员工因个人原因书面提出不休的，才可以不补（职工带薪年休假条例第五条）。改法：写清楚公司统筹安排休假，员工书面放弃的除外"),
    (r"(在本公司|在公司|本单位)[^。；\n]{0,4}(工作|入职)?满[一1]年[^。；\n]{0,8}(才|方可|后)?[^。；\n]{0,4}(享受|休)?年假", "⚠",
     "年假按员工在所有单位的累计工龄算，不是只算在本公司的时间；新员工入职当年按剩余天数折算（职工带薪年休假条例第三条及实施办法）"),
    (r"病假[^。；\n]{0,10}(不发|无|不计|停发|扣除全部|全额扣)[^。；\n]{0,4}(工资|薪)", "✘",
     "病假要发病假工资，一般不低于当地最低工资标准的 80%（各地有具体规定）"),
    (r"(怀孕|生育|结婚|孕期|哺乳)[^。；\n]{0,12}(辞退|开除|解除|自动离职|降薪|降低工资|调岗降薪)|(\d+|[一二三四五])\s*年内?[^。；\n]{0,4}(不得|不准|不能)(结婚|怀孕|生育|要孩子)", "✘!",
     "不能因结婚、怀孕、生育、哺乳辞退女员工或降低工资，也不能限制结婚生育（妇女权益保障法第四十三条、第四十八条，女职工劳动保护特别规定第五条）"),
    (r"(辞职|离职|解除劳动合同)[^。；\n]{0,12}提前\s*(4[0-9]|[5-9]\d|1\d\d|两|二|三|2|3)\s*个?(日|天|月)", "✘",
     "员工辞职只需要提前 30 日书面通知，试用期提前 3 日，公司不能要求更长（劳动合同法第三十七条）"),
    (r"(离职|辞职|自离|未满[^。；\n]{0,8})[^。；\n]{0,15}(不发|扣发|扣除|不予结算|不结算|押)[^。；\n]{0,8}(工资|薪资|薪水|奖金)|(押|扣留|压)[^。；\n]{0,4}(一个月|半个月|\d+\s*天)?[^。；\n]{0,2}工资", "✘",
     "员工已经干了的活，工资必须照付，不能以离职、没干满、没交接为由扣发或押工资（工资支付暂行规定第九条、第十五条）"),
    (r"违约金", "⚠",
     "劳动关系里只有「专项培训服务期」和「竞业限制」两种情况可以约定员工付违约金，其他（比如提前离职、违反纪律）约定了也无效（劳动合同法第二十五条）"),
    (r"(赔偿|承担|返还)[^。；\n]{0,8}(招聘费|培训费|岗前培训)", "⚠",
     "只有公司出钱送员工参加专项技术培训并约定了服务期，才能要求赔偿培训费；入职培训、岗前培训的费用不能让员工承担（劳动合同法第二十二条）"),
    (r"竞业[^。；\n]{0,20}([3-9]|三|四|五|六|七|八|九|十)\s*年", "✘",
     "竞业限制期限最长二年（劳动合同法第二十四条）"),
    (r"末位淘汰|排名最后[^。；\n]{0,8}(辞退|解除|淘汰)", "✘",
     "考核排名末位不等于「不能胜任工作」，以末位淘汰为由单方解除合同属于违法解除（最高人民法院指导案例 18 号）。改法：不胜任的先培训或调岗，仍不胜任的才可以依法解除并支付补偿"),
    (r"(公司|单位)有权[^。；\n]{0,12}(调整|调动|变更)[^。；\n]{0,8}(岗位|工作地点|工资|薪资|薪酬)|随时调岗|无条件服从[^。；\n]{0,6}(调岗|调动|安排)", "⚠",
     "调岗、调薪属于变更劳动合同，原则上要协商一致并书面确认；单方大幅调岗降薪，员工可以拒绝，甚至以此解除合同要补偿（劳动合同法第三十五条）"),
    (r"(工伤|受伤|意外)[^。；\n]{0,10}(自理|自负|个人承担|公司不(负|承担))|后果自负", "✘",
     "员工因工受伤属于工伤，公司要依法承担，约定「工伤自负」无效（工伤保险条例、劳动合同法第二十六条）"),
    (r"(禁止|不得|不允许)[^。；\n]{0,4}(谈恋爱|恋爱|办公室恋情)|(搜身|搜查[^。；\n]{0,4}(员工|个人|包))", "⚠!",
     "禁止恋爱、搜身、搜包涉及员工的人身权和隐私，搜身搜包可能违法；改成「工作期间不得影响工作秩序」这类针对行为的规定"),
    (r"(连续|累计)?旷工\s*([12]|一|二|两)\s*(个工作日|天|日)[^。；\n]{0,8}(解除|辞退|开除|除名|自动离职)", "⚠",
     "旷工一两天就解除，仲裁时可能被认为处罚过重；一般写连续 3 个工作日或一年累计 5 个工作日以上"),
    (r"(迟到|早退)[^。；\n]{0,10}(视为|按|算)[^。；\n]{0,4}旷工", "⚠",
     "迟到早退一律按旷工算，可能被认定不合理；可以写「迟到超过 X 小时未说明理由的，按旷工半天处理」这样有度的规定"),
    (r"(最终)?解释权[^。；\n]{0,4}(归|属于)", "·",
     "「解释权归公司」不影响员工依法维权，解释不能和法律、合同冲突；可以保留，不起决定作用"),
    (r"(不签|不订立|无需签订?)[^。；\n]{0,4}劳动合同|(签订?|订立)[^。；\n]{0,6}劳务(合同|协议)[^。；\n]{0,8}(全职|正式|员工)", "✘",
     "全职员工要签劳动合同，签「劳务协议」代替不能免除用工责任，超过一个月不签劳动合同要付双倍工资（劳动合同法第十条、第八十二条）"),
]

NEED = [
    (r"职工代表大会|全体(职工|员工)[^。；\n]{0,6}(讨论|大会|会议)|征求[^。；\n]{0,6}意见|平等协商", "⚠",
     "没看到民主程序的说法（经职工代表大会或全体员工讨论、平等协商）。没有走民主程序的制度，打官司时公司可能用不上（劳动合同法第四条）。跑 forms 出意见征集表和会议记录"),
    (r"公示|签收|已阅读|已经阅读|知悉|告知", "⚠",
     "没看到公示或员工签收的说法。没有公示、告知员工的制度对员工没有约束力。跑 forms 出公示通知和签收表"),
    (r"(施行|生效|执行)", "⚠", "没写从哪天开始施行"),
]

PROBATION = re.compile(r"试用期[^。；\n]{0,8}?(?:为|是|期限|定为)?\s*(\d+|[一二三四五六七八九十]+)\s*个?月")


def cn_int(s):
    if s.isdigit():
        return int(s)
    d = "一二三四五六七八九"
    if s == "十":
        return 10
    if s.startswith("十"):
        return 10 + d.index(s[1]) + 1
    if "十" in s:
        a, _, b = s.partition("十")
        return (d.index(a) + 1) * 10 + (d.index(b) + 1 if b else 0)
    return d.index(s) + 1 if s in d else 0


def cmd_check(a):
    if a.text:
        text, name = a.text, "粘贴的文字"
    else:
        if not a.file:
            raise hk.UserError("给一个 Word / txt 文件，或者用 --text 粘贴文字")
        f = hk.need_file(a.file, ".docx", ".txt", ".md")
        text, name = hk.read_text(f), f.name
    text = text.split(CHECKLIST_TITLE)[0]
    text = re.sub(r"[ \t　]+", "", text)
    if len(text) < 10:
        raise hk.UserError("内容太少，看不出写了什么")
    res = []
    for pat, lv, msg in RISK:
        keep_neg = lv.endswith("!")
        lv = lv.rstrip("!")
        for m in re.finditer(pat, text):
            if not keep_neg and re.search(NEG, text[max(0, m.start() - 20):m.end()]):
                continue
            res.append((lv, f"「{m[0]}」{msg}"))
            break
    for m in PROBATION.finditer(text):
        n = cn_int(m[1])
        if re.search(NEG, text[max(0, m.start() - 6):m.end()]) or re.search(r"不(超过|得超过|满)", text[m.start():m.end() + 6]):
            continue
        if n > 6:
            res.append(("✘", f"「{m[0]}」试用期最长六个月，而且只有三年以上合同或无固定期限合同才能约定六个月（劳动合同法第十九条），超出的部分无效，还要按转正工资赔偿"))
        elif n >= 3:
            res.append(("⚠", f"「{m[0]}」试用期 {n} 个月要配合同期限：一年以上不满三年最多两个月，三年以上才能到六个月；一刀切写死容易违法，建议写「按劳动合同期限依法约定」"))
        break
    for m in re.finditer(r"试用期的?(?:工资|薪资|薪酬)[^。；\n]{0,12}?(\d{1,3})\s*[%％]", text):
        if int(m[1]) < 80:
            res.append(("✘", f"「{m[0]}」试用期工资不得低于转正工资的 80%，也不得低于当地最低工资标准（劳动合同法第二十条）"))
            break
    for m in re.finditer(r"(发放|支付|发)[^。；\n]{0,6}(?:上上|前两)个?月[^。；\n]{0,4}工资|次次月", text):
        res.append(("⚠", f"「{m[0]}」工资至少每月支付一次，压一个月以上发放有拖欠工资的风险"))
        break
    for pat, lv, msg in NEED:
        if not re.search(pat, text):
            res.append((lv, msg))
    seen, uniq = set(), []
    for lv, msg in res:
        if msg not in seen:
            seen.add(msg)
            uniq.append((lv, msg))
    order = {"✘": 0, "⚠": 1}
    uniq.sort(key=lambda x: order.get(x[0], 2))
    print(f"检查 {name}：")
    if not uniq:
        print("  没发现明显的问题。")
    for lv, msg in uniq:
        print(f"{lv} {msg}")
    n = sum(1 for lv, _ in uniq if lv == "✘")
    print(f"\n✘ {n} 条要改（违法或大概率无效），⚠ 留意，· 参考。这是按关键词和常见问题查的，查不出写得含糊、前后矛盾的地方，还要通读一遍。")
    print("要按模板重写，跑 draft；只缺公示、签收材料的，跑 forms。")
    print(DISCLAIM)
    return 0


def cmd_laws(a):
    for k, t in LAWS:
        print(f"· {k}：{t}")
    print("\n法条是摘要，原文以国家法律法规数据库为准；各地对病假工资、婚假产假延长、最低工资另有规定。" + DISCLAIM)
    return 0


def doctor():
    import docx
    print(f"Python {sys.version.split()[0]}，python-docx {getattr(docx, '__version__', '?')}")
    print("这个技能在本机运行，不联网、不用 Key。")
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="rh.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("fields", help="员工手册要填什么；--out 出填写单")
    c.add_argument("--out")
    c = s.add_parser("draft", help="按公司情况出员工手册 Word（带公示、签收附件）")
    c.add_argument("--set", nargs="+", metavar="名称=内容")
    c.add_argument("--data", help="填写单 .txt 或 .json")
    c.add_argument("--skip", nargs="+", metavar="章名", help="去掉某几章")
    c.add_argument("--name", default="员工手册", help="制度名称，默认 员工手册")
    c.add_argument("--out")
    c = s.add_parser("forms", help="只出民主程序、公示、签收表（给已有的制度用）")
    c.add_argument("--name", default="员工手册", help="制度名称，比如 考勤管理制度")
    c.add_argument("--company")
    c.add_argument("--hr", help="收意见、管签收的部门或人")
    c.add_argument("--date", help="施行日期")
    c.add_argument("--days", type=int, default=7, help="公示几天，默认 7")
    c.add_argument("--out")
    c = s.add_parser("check", help="检查现有的规章制度、员工手册")
    c.add_argument("file", nargs="?")
    c.add_argument("--text", help="直接粘贴文字")
    s.add_parser("laws", help="用到的法条摘要")
    return hk.run(p, {"fields": cmd_fields, "draft": cmd_draft, "forms": cmd_forms, "check": cmd_check, "laws": cmd_laws}, argv)


if __name__ == "__main__":
    sys.exit(main())
