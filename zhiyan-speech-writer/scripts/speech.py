"""致辞、发言稿（婚礼致辞、证婚词、年会致辞、寿宴、开业、升学宴、家长会、开学典礼、退休欢送、获奖感言、竞聘、悼词）：
按场合核对时长、结构、忌讳词、没填的地方、长句和口头禅；出打印稿、大字版提词稿、手卡 Word。本机运行，免费，不联网。"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import hk_route as hk
import speech_parse as S

SAMPLES = {
    "婚礼": ("证婚词示例.md", """# 证婚词
场合：婚礼（证婚人）
时长：2.5 分钟

尊敬的各位来宾、亲爱的朋友们：

大家中午好！我是新郎陈浩的大学老师王建国。今天受两位新人的邀请担任证婚人，我感到非常荣幸。

【停顿，看向新人】七年前，陈浩还是我班上那个总坐第一排、做实验最认真的学生。有一次实验做到晚上十点，他接了个电话，说要去车站接一个人。后来我才知道，那个人就是今天的新娘林晓雨。从那以后，每到周五，实验室里总能看到他提前把数据整理好，准时去赶最后一班车。

这七年里，他们一个在北京读研，一个在杭州工作，见面要坐五个小时的高铁。异地的日子不容易，但他们把彼此放在了每一个计划里。去年陈浩毕业，第一件事就是把简历投到了杭州。

在这里，我郑重宣布：陈浩先生与林晓雨女士，自愿结为夫妻，感情真挚，婚姻合法有效。

作为老师，我想送给你们两句话。第一句，过日子像做实验，有失败、有重来，要耐心，也要互相记录、互相提醒。第二句，以后的路换成两个人一起走，遇到事情多商量，把对方的事当成自己的事。

衷心祝愿你们相亲相爱、白头偕老！也感谢各位来宾的光临，祝大家身体健康、万事如意！谢谢大家！
"""),
    "年会": ("年会致辞示例.md", """# 2027 年度年会致辞
场合：年会（总经理）
时长：2.5 分钟

尊敬的各位来宾、亲爱的同事们：

大家晚上好！辞旧迎新之际，我们欢聚一堂。首先，我代表公司管理层，向一年来辛勤付出的每一位同事，向一直支持我们的客户和合作伙伴，表示衷心的感谢！

这一年，我们过得不容易，也走得很扎实。全年完成销售额 1.2 亿元，比去年增长 18%；新开了成都、西安两个办事处；客户满意度第一次超过 95%。

数字背后是一个个具体的人。三月份华东大客户临时加单，生产部连续加班两周，按时交付了 3 万件货；九月份系统升级，技术部的同事凌晨两点还在机房，第二天早上系统照常运行；还有售后组的小周，一年接了 4000 多个电话，没有一个投诉。我想请大家把掌声送给他们！【停顿，等掌声】

新的一年，我们有三件事要做好。第一，把产品质量再往上提一步，返修率降到 1% 以内。第二，把新办事处真正做起来，让西南、西北的客户也能当天得到服务。第三，把同事们的待遇和成长放在前面，明年起开设内部培训课，每个人每年至少参加一次。

路要一步一步走，事要一件一件做。相信只要我们心往一处想、劲往一处使，2028 年一定会更好！

最后，祝大家新年快乐、身体健康、阖家幸福！今晚吃好、玩好！谢谢大家！
"""),
    "寿宴": ("寿宴致辞示例.md", """# 父亲七十大寿致辞
场合：寿宴（儿子）
时长：2 分钟

尊敬的各位长辈、各位亲朋好友：

大家中午好！我是李建华的大儿子李明。今天是我父亲七十岁大寿，首先，我代表全家，感谢各位在百忙之中赶来，为父亲祝寿！

我父亲年轻时在镇上的农机站当修理工，一干就是三十年。小时候我最喜欢做的事，就是放学后去站里看他修拖拉机。他手上总是有油，衣服上总是有补丁，可他从来没让我们兄妹三个缺过一本书、一支笔。

我上高中那年，家里收成不好。父亲连着三个冬天去县城工地打零工，过年回来手上全是冻疮，却笑着说城里的饭好吃。那时候我不懂，后来自己当了父亲，才明白他是把苦都咽下去了。

如今我们兄妹都成了家，父亲却还是闲不住，每天早上五点起来侍弄菜园，谁家东西坏了还是第一个去帮忙。

【举杯】爸，您辛苦了一辈子，以后换我们来照顾您。请大家一起举杯，祝我父亲福如东海、寿比南山，身体健康、天天开心！也祝各位来宾万事如意！干杯！
"""),
    "家长会": ("家长会发言稿示例.md", """# 家长会家长代表发言
场合：家长会（家长代表）
时长：2.5 分钟

尊敬的各位老师、亲爱的家长朋友们：

大家好！我是三年级二班刘子涵的妈妈。很感谢王老师给我这个机会，和大家交流一点陪孩子的体会。说是经验谈不上，都是我们家这两年慢慢摸索出来的做法。

第一个做法，是把读书变成每天的固定时间。我们家晚饭后有半小时的读书时间，电视关掉，手机放到客厅的篮子里，我和孩子爸爸也各拿一本书。刚开始孩子坐不住，十分钟就跑了；坚持了一学期，现在到点她自己就去拿书。

第二个做法，是作业让孩子自己检查。以前我天天帮她对答案，后来发现她越来越依赖我。现在我只问一句：你自己检查了几遍？错了的题，让她讲给我听为什么错。一开始错得多了，可三个月以后，她的粗心少了很多。

第三个做法，是多听孩子说学校里的事。每天睡前，我们有十分钟聊天时间，她说什么我都听着，不急着讲道理。很多时候，孩子在学校遇到的小委屈、小开心，就是在这十分钟里说出来的。

当然，我们家也有做得不好的地方，比如运动时间不够，这学期正在改。

最后，我代表全体家长，感谢王老师和各位任课老师的辛苦付出！老师们把孩子当成自己的孩子，我们家长一定好好配合。祝老师们工作顺利、身体健康！谢谢大家！
"""),
    "获奖感言": ("获奖感言示例.md", """# 获奖感言
场合：获奖感言（年度优秀员工）
时长：1.5 分钟

尊敬的各位领导、亲爱的同事们：

大家好！站在这里，我心里很激动，也有点不好意思。这份荣誉不是我一个人的。

首先要感谢我的部门经理张姐。我刚来的时候连报表都做不好，是她一个周末一个周末地带着我改。还要感谢客服组的同事们，今年最忙的那两个月，大家轮流加班，没有一个人喊累。

这一年我最大的收获，是明白了把一件小事做到底的分量。一个客户的问题，我们跟了四十多天，最后他给我们写了一封感谢信。那一刻我觉得，所有的辛苦都值得。

新的一年，我会继续努力，把这份荣誉当成新的起点。谢谢大家！
"""),
}


def load(a):
    f = hk.need_file(a.file, ".txt", ".md", ".docx")
    return f, S.parse(hk.read_text(f))


def show(issues):
    for lv, msg, tip in issues:
        print(f"{lv} {msg}" + (f"：{tip}" if tip else ""))
    return [x for x in issues if x[0] == "✘"]


def brief(d, a):
    key, _ = S.scene(d, a.scene)
    cpm = S.cpm_of(d, a.cpm, a.scene)
    lim, src = S.seconds_limit(d, a.minutes, a.scene)
    n = S.spoken("\n".join(d.lines))
    print(f"《{d.title or '致辞'}》 场合：{key}；{len(d.segs)} 段，约 {n} 字；按每分钟 {cpm} 字约 {S.mmss(n / cpm * 60)}，"
          f"限时 {S.mmss(lim)}（{src}）")
    return cpm


def cmd_check(a):
    _, d = load(a)
    brief(d, a)
    issues = S.check(d, a.minutes, a.scene, a.cpm)
    if not issues:
        print("没发现问题。")
        return 0
    print("")
    bad = show(issues)
    print(f"\n{len(bad)} 个要改，{len(issues) - len(bad)} 个提醒。")
    return 1 if bad else 0


def cmd_time(a):
    _, d = load(a)
    cpm = brief(d, a)
    lim, _ = S.seconds_limit(d, a.minutes, a.scene)
    print("")
    for name, ls, n, s, acc in S.timing(d, cpm):
        head = S.clean(ls[0]).strip()[:18] if ls else ""
        flag = "  ← 超时" if acc > lim * 1.02 else ""
        print(f"  {S.mmss(acc - s)}–{S.mmss(acc)}  {n:>4} 字  {head}…{flag}")
    tot = S.spoken("\n".join(d.lines))
    if tot / cpm * 60 > lim:
        print(f"\n超了 {S.mmss(tot / cpm * 60 - lim)}，要删约 {int(tot - lim / 60 * cpm)} 字")
    print(f"\n按每分钟 {cpm} 字估算（正式场合一般 180–220 字，紧张时会变快）；【】里的提示不算。真讲之前对着计时器念一遍最准。")
    return 0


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


def _rich(p, text, size, name="宋体", base_bold=False):
    """**加粗** 加粗，【提示】标红不念"""
    for part in re.split(r"(【[^】]*】|\*\*[^*]+\*\*)", text):
        if not part:
            continue
        if part.startswith("【"):
            _font(p.add_run(part), max(size - 4, 10), False, "黑体", "C00000")
        elif part.startswith("**"):
            _font(p.add_run(part[2:-2]), size, True, "黑体")
        else:
            _font(p.add_run(part), size, base_bold, name)


def _para(doc, text, size, name="宋体", center=False, indent=True, space=1.5, after=0, bold=False, color=None):
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Pt
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.line_spacing = space
    pf.space_after = Pt(after)
    if center:
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    elif indent:
        pf.first_line_indent = Pt(size * 2)
    if color:
        _font(p.add_run(text), size, bold, name, color)
    else:
        _rich(p, text, size, name, bold)
    return p


def _doc(w_cm=21, h_cm=29.7, margin=2.5):
    from docx import Document
    from docx.shared import Cm
    doc = Document()
    s = doc.sections[0]
    s.page_width, s.page_height = Cm(w_cm), Cm(h_cm)
    s.left_margin = s.right_margin = s.top_margin = s.bottom_margin = Cm(margin)
    return doc


def is_salute(i, ln):
    return i == 0 and re.search(S.OPEN, ln) and re.search(r"[：:]$", ln.strip())


def print_doc(d, path, cpm):
    doc = _doc()
    _para(doc, d.title or "致辞", 18, "黑体", True)
    meta = "　".join(f"{k}：{v}" for k, v in d.meta.items() if k in ("场合", "场景", "身份", "致辞人", "发言人", "时长") and v)
    n = S.spoken("\n".join(d.lines))
    if meta:
        _para(doc, meta, 10.5, center=True, color="7F7F7F")
    _para(doc, f"约 {n} 字，约 {S.mmss(n / cpm * 60)}", 10.5, center=True, color="7F7F7F", after=6)
    i = 0
    for name, ls in d.segs:
        if not re.match(r"^第 \d+ 段$|^开头$", name):
            _para(doc, name, 14, "黑体", indent=False, after=2, bold=True)
        for ln in ls:
            _para(doc, ln, 14, "宋体", indent=not is_salute(i, ln), after=4)
            i += 1
    doc.save(path)


def big_doc(d, path, cpm):
    """大字版：一句一行，逗号后空一格当换气，每段标这段从第几分几秒开始"""
    doc = _doc(margin=2)
    _para(doc, d.title or "致辞", 26, "黑体", True, after=10)
    for name, ls, n, s, acc in S.timing(d, cpm):
        _para(doc, f"▼ {S.mmss(acc - s)}", 11, "黑体", indent=False, color="2F5597", after=0)
        for ln in ls:
            for sen in S.sentences(ln) or [ln]:
                sen = "".join(x if x.startswith("【") else re.sub(r"([，,])(?!$)", "\\1　", x)
                              for x in re.split(r"(【[^】]*】)", sen.strip()))
                _para(doc, sen, 26, "黑体", indent=False, space=1.3, after=6)
    doc.save(path)


def card_doc(d, path, cpm):
    """手卡：A6 竖版，一段一张，右下角写第几张、讲到这里几分几秒"""
    from docx.enum.section import WD_SECTION
    doc = _doc(10.5, 14.8, 1.0)
    rows = S.timing(d, cpm)
    for k, (name, ls, n, s, acc) in enumerate(rows):
        if k:
            sec = doc.add_section(WD_SECTION.NEW_PAGE)
            sec.page_width, sec.page_height = doc.sections[0].page_width, doc.sections[0].page_height
        for ln in ls:
            _para(doc, ln, 18, "黑体", indent=False, space=1.35, after=4)
        _para(doc, f"{k + 1} / {len(rows)}　到这里 {S.mmss(acc)}", 9, "黑体", indent=False, color="7F7F7F")
    doc.save(path)


def cmd_word(a):
    f, d = load(a)
    cpm = S.cpm_of(d, a.cpm, a.scene)
    base = Path(a.out).expanduser() if a.out else Path(f"{d.title or f.stem}")
    out = hk.new_path(base.with_suffix(".docx"))
    print_doc(d, out, cpm)
    print(f"打印稿：{out}（宋体四号、1.5 倍行距）")
    if a.big:
        b = hk.new_path(out.with_name(out.stem + "-大字版.docx"))
        big_doc(d, b, cpm)
        print(f"大字版：{b}（一句一行，逗号后空一格换气，每段开头标从第几分几秒开始，可以放平板上当提词器）")
    if a.card:
        c = hk.new_path(out.with_name(out.stem + "-手卡.docx"))
        card_doc(d, c, cpm)
        print(f"手卡：{c}（A6 一段一张，打印后裁开，右下角是第几张和时间）")
    bad = [x for x in S.check(d, a.minutes, a.scene, a.cpm) if x[0] == "✘"]
    if bad:
        print("")
        show(bad)
        print(f"{len(bad)} 个要改，Word 已经按现在的内容出了")
    return 0


def cmd_scenes(a):
    for k, (alias, mins, cpm, parts, taboo, tip) in S.SCENES.items():
        print(f"{k}（{'、'.join(alias[:4])}…）：建议 {mins:g} 分钟，每分钟约 {cpm} 字，约 {int(mins * cpm)} 字")
        print(f"    结构：{' → '.join(p[0] for p in parts)}")
        if taboo:
            print(f"    避开：{'、'.join(taboo)}")
        print(f"    {tip}")
    print("\n稿子开头写「场合：婚礼（证婚人）」就按这个场合核对；`--scene 年会` 也行。")
    return 0


def cmd_sample(a):
    if a.kind not in SAMPLES:
        raise hk.UserError(f"示例有：{'、'.join(SAMPLES)}；其他场合跑 scenes 看结构")
    name, txt = SAMPLES[a.kind]
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path(name))
    out.write_text(txt, encoding="utf-8")
    print(f"示例：{out}")
    print("格式：# 标题；开头写「场合：…」「时长：3 分钟」；下面一段一行。【】是动作提示（停顿、举杯），不念、不算字数；**词** 是要重读的。")
    print("示例里的人名、经历都是编的，要换成你自己的事。")
    return 0


def doctor():
    import docx
    print(f"Python {sys.version.split()[0]}，python-docx {getattr(docx, '__version__', '?')}")
    print("这个技能不联网、不用 Key。")
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="speech.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("sample", help="示例：" + "、".join(SAMPLES))
    c.add_argument("kind", nargs="?", default="婚礼")
    c.add_argument("--out")
    s.add_parser("scenes", help="各场合的时长、结构、忌讳")
    for name, hp in (("check", "核对"), ("time", "每段讲到几分几秒"), ("word", "打印稿、大字版、手卡")):
        c = s.add_parser(name, help=hp)
        c.add_argument("file")
        c.add_argument("--scene", help="场合，如 婚礼、年会、寿宴")
        c.add_argument("--minutes", type=float, help="限时（分钟）")
        c.add_argument("--cpm", type=int, help="每分钟字数")
        if name == "word":
            c.add_argument("--big", action="store_true", help="另出大字版")
            c.add_argument("--card", action="store_true", help="另出手卡")
            c.add_argument("--out")
    return hk.run(p, {"sample": cmd_sample, "scenes": cmd_scenes, "check": cmd_check, "time": cmd_time, "word": cmd_word}, argv)


if __name__ == "__main__":
    sys.exit(main())
