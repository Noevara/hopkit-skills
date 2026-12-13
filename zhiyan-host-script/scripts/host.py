"""主持词、串词（年会、婚礼、晚会、班会、活动）：按节目单排流程、估每个环节几点开始，核对串词报的节目名和表演者、
同类节目挨着、开场结束、过渡的话重复、双人分配；出主持稿 Word、A6 主持手卡、流程表 Excel。本机运行，免费，不联网。"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import hk_route as hk
import host_parse as H

SAMPLES = {
    "年会": ("年会主持词示例.md", """# 2027 年度年会主持词
场合：年会
主持人：A 王磊、B 李娜
开始：18:30
限时：60 分钟

## 开场
A：尊敬的各位领导、各位来宾，亲爱的同事们，
B：大家晚上好！
A：辞旧迎新，我们又一次欢聚在这里。我是主持人王磊。
B：我是主持人李娜。过去一年，每一位同事都付出了很多，今晚就是属于大家的夜晚。
A：现在我宣布，2027 年度年会正式开始！

## 领导致辞 | 张总经理 | 5 分钟
B：一年的成绩，离不开公司的掌舵人。下面有请总经理张建国先生为我们致辞，大家掌声欢迎！

## 舞蹈《青春飞扬》| 市场部 | 4 分钟
A：感谢张总的致辞。新的一年，我们要更有干劲！
B：说到干劲，市场部的伙伴们可是练了整整一个月。请欣赏舞蹈《青春飞扬》！

## 小品《加班那些事》| 技术部 | 8 分钟
A：舞跳得真带劲！不过说到加班，技术部的同事一定最有发言权。
B：他们把这一年的加班故事编成了小品，请看《加班那些事》。

## 抽奖：三等奖 | 10 名 | 6 分钟
A：笑声过后，大家最期待的环节来了！
B：今晚的三等奖一共 10 名，奖品是蓝牙耳机。有请行政部刘经理上台抽奖！

## 歌曲《平凡之路》| 销售部 陈晨 | 4 分钟
A：恭喜获奖的同事！没抽中的也别着急，后面还有二等奖和一等奖。
B：接下来，让我们把舞台交给销售冠军陈晨，他带来一首《平凡之路》。

## 颁奖：年度优秀员工 | 15 分钟
A：一首好歌，唱出了我们每个人的这一年。
B：这一年，有这样一群人，默默做好每一件小事。下面进入年度优秀员工颁奖环节，有请获奖同事上台！

## 结束
A：美好的时光总是过得很快。
B：感谢每一位同事一年来的付出，也感谢各位来宾的光临！
A：祝大家新年快乐、身体健康、阖家幸福！
B：2027 年度年会到此结束，回家路上注意安全，带好随身物品。我们明年再见！
"""),
    "婚礼": ("婚礼主持词示例.md", """# 婚礼主持词
场合：婚礼
主持人：主持人 周明
开始：11:58
限时：25 分钟

## 开场
主持人：尊敬的各位来宾、亲爱的朋友们，大家中午好！
主持人：今天是 2027 年 5 月 20 日，我们在这里，共同见证陈浩先生和林晓雨女士的婚礼。
主持人：我是今天的主持人周明。婚礼仪式现在开始！

## 新郎入场 | 2 分钟
主持人：首先有请今天最帅气的新郎，陈浩先生！

## 新娘入场 | 3 分钟
主持人：七年前，他在车站等她下车；七年后，他在这里等她走向自己。有请新娘林晓雨女士，在父亲的陪伴下入场！

## 证婚人致辞 | 王建国老师 | 3 分钟
主持人：两位新人的爱情，有一位老师从头看到了尾。有请新郎的大学老师王建国先生为新人证婚！

## 交换戒指 | 2 分钟
主持人：感谢王老师。请两位新人面对面，为对方戴上戒指。这一枚戒指，戴上的是一辈子的承诺。

## 改口敬茶 | 5 分钟
主持人：有请双方父母上台。从今天起，你们多了一个孩子。请新人为父母敬茶改口！

## 新人父母致辞 | 新娘父亲 | 3 分钟
主持人：女儿出嫁，父亲有很多话想说。有请新娘的父亲林国平先生讲话。

## 结束
主持人：感谢各位亲朋好友见证这一刻，祝两位新人白头偕老、幸福美满！
主持人：婚礼仪式到此圆满结束，喜宴马上开始，请大家吃好喝好！
"""),
    "晚会": ("元旦晚会主持词示例.md", """# 初二（3）班元旦晚会主持词
场合：元旦晚会
主持人：甲 刘子涵、乙 张一鸣
开始：14:00
限时：30 分钟

## 开场
甲：尊敬的老师们，亲爱的同学们，
乙：大家下午好！
甲：新年的钟声就要敲响，今天我们欢聚在初二（3）班，一起迎接 2028 年。
乙：我宣布，初二（3）班元旦晚会现在开始！

## 班主任讲话 | 王老师 | 3 分钟
甲：这一年，最操心我们的就是王老师。有请王老师讲话！

## 合唱《明天会更好》| 全班 | 4 分钟
乙：谢谢王老师！老师的话我们记在心里。
甲：下面，请全班同学一起合唱《明天会更好》！

## 相声《我的寒假计划》| 李想 赵阳 | 6 分钟
乙：歌唱完了，该笑一笑了。
甲：有请李想、赵阳带来相声《我的寒假计划》！

## 游戏：你画我猜 | 10 分钟
乙：笑完了，咱们动动脑！每组派两个人上台，一个画一个猜，猜对最多的组有奖品。

## 舞蹈《小小少年》| 文艺委员 陈思 等 | 4 分钟
甲：游戏真精彩！下面请欣赏舞蹈《小小少年》，表演者是陈思和她的小伙伴们。

## 结束
乙：快乐的时光总是过得很快。
甲：祝老师们新年快乐、工作顺利！
乙：祝同学们新年快乐、学习进步！
合：初二（3）班元旦晚会到此结束，我们新年见！
"""),
}


def load(a):
    f = hk.need_file(a.file, ".txt", ".md", ".docx")
    return f, H.parse(hk.read_text(f))


def show(issues):
    for lv, msg, tip in issues:
        print(f"{lv} {msg}" + (f"：{tip}" if tip else ""))
    return [x for x in issues if x[0] == "✘"]


def brief(d, a):
    cpm = H.cpm_of(d, a.cpm)
    rows = H.timing(d, cpm)
    talk = sum(r[1] for r in rows)
    show_s = sum(r[2] for r in rows)
    lim = H.limit_of(d, a.minutes)
    sps = d.hosts
    print(f"《{d.title or '主持词'}》 {H.scene_of(d)}；{len(d.segs)} 个环节，其中节目 {sum(g.is_show for g in d.segs)} 个；"
          f"主持人 {len(sps)} 位（{'、'.join(sps) or '没分'}）")
    print(f"串词约 {H.mmss(talk)}（每分钟 {cpm} 字），节目和环节 {H.mmss(show_s)}，整场约 {H.mmss(talk + show_s)}"
          + (f"，限时 {H.mmss(lim)}" if lim else ""))
    return cpm


def cmd_check(a):
    _, d = load(a)
    brief(d, a)
    issues = H.check(d, a.minutes, a.cpm)
    if not issues:
        print("没发现问题。")
        return 0
    print("")
    bad = show(issues)
    print(f"\n{len(bad)} 个要改，{len(issues) - len(bad)} 个提醒。")
    return 1 if bad else 0


def flow_rows(d, cpm):
    st = H.start_of(d)
    out = []
    for i, (g, talk, sh, t0, t1) in enumerate(H.timing(d, cpm), 1):
        when = H.clock(st + t0) if st is not None else H.mmss(t0)
        sp = "、".join(dict.fromkeys(s for s, _ in g.lines if s))
        first = H.clean(g.lines[0][1])[:24] if g.lines else ""
        out.append((i, when, g.kind, g.name, g.who, H.mmss(t1 - t0), sp, first))
    return out


def cmd_flow(a):
    f, d = load(a)
    cpm = brief(d, a)
    st = H.start_of(d)
    print("")
    for i, when, kind, name, who, dur, sp, first in flow_rows(d, cpm):
        print(f"  {i:>2}. {when:>5}  {name}" + (f"（{who}）" if who else "") + f"  {dur}" + (f"  主持：{sp}" if sp else ""))
    end = H.timing(d, cpm)[-1][4]
    print(f"\n预计 {H.clock(st + end)} 结束" if st is not None else "\n开头写「开始：18:30」就按钟点排")
    if a.xlsx is not None:
        out = hk.new_path(Path(a.xlsx).expanduser() if a.xlsx else Path(f"{d.title or f.stem}-流程表.xlsx"))
        flow_xlsx(d, cpm, out)
        print(f"流程表：{out}（给音响、灯光、后台各一份）")
    return 0


def flow_xlsx(d, cpm, path):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    wb = Workbook()
    ws = wb.active
    ws.title = "流程表"
    ws.append([d.title or "活动流程"])
    ws.merge_cells("A1:H1")
    ws["A1"].font = Font(size=14, bold=True)
    ws["A1"].alignment = Alignment(horizontal="center")
    head = ["序号", "时间", "类型", "环节 / 节目", "表演者 / 嘉宾", "时长", "主持人", "串词开头（音响灯光听这句准备）"]
    ws.append(head)
    thin = Side(style="thin", color="999999")
    for r in flow_rows(d, cpm):
        ws.append(list(r))
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.border = Border(top=thin, bottom=thin, left=thin, right=thin)
            c.alignment = Alignment(vertical="center", wrap_text=True)
    for c in ws[2]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="E7EEF7")
    for col, w in zip("ABCDEFGH", (6, 8, 8, 26, 18, 8, 12, 36)):
        ws.column_dimensions[col].width = w
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    wb.save(path)


# ---------- Word ----------

def _font(run, size, bold=False, name="宋体", color=None):
    from docx.oxml.ns import qn
    from docx.shared import Pt, RGBColor
    run.font.name = name
    run._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), name)
    run.font.size = Pt(size)
    run.bold = bold
    if color:
        run.font.color.rgb = RGBColor.from_string(color)


def _para(doc, size, space=1.5, after=0, center=False, shade=None):
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Pt
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing = space
    p.paragraph_format.space_after = Pt(after)
    if center:
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    if shade:
        sh = OxmlElement("w:shd")
        sh.set(qn("w:val"), "clear")
        sh.set(qn("w:fill"), shade)
        p._p.get_or_add_pPr().append(sh)
    return p


def _text(p, text, size, name="宋体", bold=False):
    for part in re.split(r"(【[^】]*】|\*\*[^*]+\*\*)", text):
        if not part:
            continue
        if part.startswith("【"):
            _font(p.add_run(part), max(size - 3, 9), False, "黑体", "C00000")
        elif part.startswith("**"):
            _font(p.add_run(part[2:-2]), size, True, "黑体")
        else:
            _font(p.add_run(part), size, bold, name)


COLORS = ("1F4E79", "A0282D", "385723", "7030A0")


def _line(doc, d, sp, text, size, space=1.5, after=3):
    p = _para(doc, size, space, after)
    if sp:
        k = d.speakers.index(sp) if sp in d.speakers else 0
        _font(p.add_run(f"{sp}："), size, True, "黑体", COLORS[k % len(COLORS)])
    _text(p, text, size)


def _doc(w_cm=21, h_cm=29.7, margin=2.2):
    from docx import Document
    from docx.shared import Cm
    doc = Document()
    s = doc.sections[0]
    s.page_width, s.page_height = Cm(w_cm), Cm(h_cm)
    s.left_margin = s.right_margin = s.top_margin = s.bottom_margin = Cm(margin)
    return doc


def script_doc(d, path, cpm):
    doc = _doc()
    _font(_para(doc, 18, center=True).add_run(d.title or "主持词"), 18, True, "黑体")
    meta = "　".join(f"{k}：{v}" for k, v in d.meta.items() if k in ("场合", "主持人", "开始", "地点", "日期"))
    if meta:
        _font(_para(doc, 10.5, center=True, after=6).add_run(meta), 10.5, False, "宋体", "7F7F7F")
    st = H.start_of(d)
    for g, talk, sh, t0, t1 in H.timing(d, cpm):
        when = H.clock(st + t0) if st is not None else H.mmss(t0)
        lab = "表演：" if g.is_show else ("讲话：" if g.kind == "致辞" else "")
        head = f"{when}　{g.name}" + (f"　{lab}{g.who}" if g.who else "") + (f"　{g.minutes:g} 分钟" if g.minutes else "")
        _font(_para(doc, 12, 1.2, 4, shade="E7EEF7").add_run(head), 12, True, "黑体")
        for sp, t in g.lines:
            _line(doc, d, sp, t, 14)
    doc.save(path)


def card_doc(d, path, cpm):
    """A6 手卡：一个环节一张；上面写第几项、几点，下面写下一个是什么，换卡时心里有数"""
    from docx.enum.section import WD_SECTION
    doc = _doc(10.5, 14.8, 0.9)
    rows = H.timing(d, cpm)
    st = H.start_of(d)
    for k, (g, talk, sh, t0, t1) in enumerate(rows):
        if k:
            sec = doc.add_section(WD_SECTION.NEW_PAGE)
            sec.page_width, sec.page_height = doc.sections[0].page_width, doc.sections[0].page_height
        when = H.clock(st + t0) if st is not None else H.mmss(t0)
        _font(_para(doc, 10, 1.1, 4).add_run(f"{k + 1} / {len(rows)}　{when}　{g.name}"), 10, True, "黑体", "2F5597")
        for sp, t in g.lines:
            _line(doc, d, sp, t, 16, 1.3, 4)
        if not g.lines:
            _font(_para(doc, 12).add_run("（这一项没有串词）"), 12, False, "黑体", "7F7F7F")
        nxt = rows[k + 1][0] if k + 1 < len(rows) else None
        tail = f"下一项：{nxt.name}" + (f"（{nxt.who}）" if nxt and nxt.who else "") if nxt else "最后一张"
        _font(_para(doc, 9, 1.1).add_run(tail), 9, False, "黑体", "7F7F7F")
    doc.save(path)


def cmd_word(a):
    f, d = load(a)
    cpm = H.cpm_of(d, a.cpm)
    base = Path(a.out).expanduser() if a.out else Path(f"{d.title or f.stem}")
    out = hk.new_path(base.with_suffix(".docx"))
    script_doc(d, out, cpm)
    print(f"主持稿：{out}（每个环节标几点开始，主持人名字分颜色）")
    if a.card:
        c = hk.new_path(out.with_name(out.stem + "-手卡.docx"))
        card_doc(d, c, cpm)
        print(f"手卡：{c}（A6 一个环节一张，左上角是第几项和几点，最下面写下一项，打印后裁开）")
    if a.xlsx:
        x = hk.new_path(out.with_name(out.stem + "-流程表.xlsx"))
        flow_xlsx(d, cpm, x)
        print(f"流程表：{x}")
    bad = [x for x in H.check(d, a.minutes, a.cpm) if x[0] == "✘"]
    if bad:
        print("")
        show(bad)
        print(f"{len(bad)} 个要改，Word 已经按现在的内容出了")
    return 0


def cmd_sample(a):
    if a.kind not in SAMPLES:
        raise hk.UserError(f"示例有：{'、'.join(SAMPLES)}")
    name, txt = SAMPLES[a.kind]
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path(name))
    out.write_text(txt, encoding="utf-8")
    print(f"示例：{out}")
    print("格式：# 标题；开头写 场合、主持人、开始（几点）、限时；每个环节一行「## 节目名《作品》| 表演者 | 4 分钟」，"
          "下面一行一句串词，「A：」「B：」分主持人；【】是动作提示，不念。")
    print("示例里的人名、节目都是编的，要换成你们的节目单。")
    return 0


def doctor():
    import docx
    import openpyxl
    print(f"Python {sys.version.split()[0]}，python-docx {getattr(docx, '__version__', '?')}，openpyxl {openpyxl.__version__}")
    print("这个技能不联网、不用 Key。")
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="host.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("sample", help="示例：" + "、".join(SAMPLES))
    c.add_argument("kind", nargs="?", default="年会")
    c.add_argument("--out")
    for name, hp in (("check", "核对"), ("flow", "流程：每个环节几点开始"), ("word", "主持稿、手卡")):
        c = s.add_parser(name, help=hp)
        c.add_argument("file")
        c.add_argument("--minutes", type=float, help="整场限时（分钟）")
        c.add_argument("--cpm", type=int, help="串词每分钟字数，默认 210")
        if name == "flow":
            c.add_argument("--xlsx", nargs="?", const="", help="另出流程表 Excel")
        if name == "word":
            c.add_argument("--card", action="store_true", help="另出 A6 手卡")
            c.add_argument("--xlsx", action="store_true", help="另出流程表 Excel")
            c.add_argument("--out")
    return hk.run(p, {"sample": cmd_sample, "check": cmd_check, "flow": cmd_flow, "word": cmd_word}, argv)


if __name__ == "__main__":
    sys.exit(main())
