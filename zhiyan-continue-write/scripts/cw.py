"""续写·扩写：比对原文和续写（扩写）稿，核对字数、重复和车轱辘话、照抄原文、新冒出来的人名、和人物设定对不上的性别年龄、人称视角、句子长短和对话比例、AI 腔、结尾没写完；把原文和续写合成一份 Word 或 txt。
本机运行，免费，不联网。"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import hk_route as hk
import cw_rules as R

ORIG = """雨下到第三天，社区医院的走廊里全是湿鞋印。

林晚把最后一份体温记录夹进文件夹，抬头看见窗外站着一个人。是送快递的陈默，雨衣帽子压得很低，手里抱着一个纸箱，没往里走。

“进来吧，外面冷。”林晚推开门。

陈默摇头：“不了，鞋脏。这箱是周阿婆的药，她家没人开门，电话也打不通。”

林晚愣了一下。周阿婆七十八了，一个人住在七号楼五层，每周二都会下来量血压。今天是周四，她这周没来。

“你敲了多久？”

“十来分钟。屋里电视开着，声音挺大。”

林晚把文件夹往桌上一放，从抽屉里摸出那串备用钥匙。钥匙是阿婆去年塞给她的，说万一哪天自己摔了，好歹有人进得去门。

“走，我跟你上去。”
"""

NEW = """两个人一前一后冲进雨里。七号楼没有电梯，楼道灯坏了两盏，陈默打开手机电筒走在前面。

到了五楼，电视声果然隔着门传出来，是一出老戏，锣鼓敲得很响。林晚拍门喊了两声“阿婆”，没人应。

她把钥匙插进锁孔，手有点抖，拧了两次才拧开。

屋里很暗，只有电视的光一闪一闪。周阿婆靠在沙发上，腿上盖着毯子，脸色发灰。林晚蹲下去摸她的手，是凉的，可脉搏还在，跳得又快又轻。

“阿婆，阿婆，能听见我说话吗？”

阿婆的眼皮动了动，嘴里含含糊糊说了句什么。林晚凑近了才听清：“药……没吃。”

陈默已经在拨 120 了。他一边报地址，一边把纸箱撕开，抬头问：“是不是这个？”

林晚接过来看了一眼，是降压药，阿婆家里的那瓶应该早就吃完了。她没急着喂药，先让陈默把窗户打开一条缝，又把阿婆的头垫高了一点。

“救护车十分钟到。”陈默挂了电话，“我下去接，楼道黑，他们找不着。”

他转身就跑，雨衣上的水甩了一地。林晚握着阿婆的手，听见楼下一声一声的脚步越来越远，电视里那出戏还在唱。
"""

SETTING = """人物：林晚，女，27 岁，社区医院护士
人物：陈默，男，30 岁，快递员
人物：周阿婆，女，78 岁，独居老人，住七号楼五层
地点：南方小城的老小区，下了三天雨
视角：第三人称，跟着林晚
"""


def show(issues):
    for lv, msg, tip in issues:
        print(f"  {lv} {msg}" + (f"：{tip}" if tip else ""))


def read(f, what):
    p = hk.need_file(f, ".txt", ".md", ".docx", ".markdown")
    t = hk.read_text(p)
    if not t.strip():
        raise hk.UserError(f"{what}「{p.name}」是空的")
    return p, t


def target(s):
    if not s:
        return None
    m = re.fullmatch(r"\s*(\d+(?:\.\d+)?)\s*(万|千|百|k|K|w|W)?\s*字?\s*", str(s))
    if not m:
        raise hk.UserError(f"--target 写字数，比如 2000 或 3千，不认识「{s}」")
    n = float(m[1]) * {"万": 10000, "w": 10000, "W": 10000, "千": 1000, "百": 100, "k": 1000, "K": 1000}.get(m[2] or "", 1)
    return int(n)


def cmd_sample(a):
    d = Path(a.out).expanduser() if a.out else Path(".")
    d.mkdir(parents=True, exist_ok=True)
    for name, text in (("原文示例.txt", ORIG), ("续写示例.txt", NEW), ("人物设定示例.txt", SETTING)):
        f = hk.new_path(d / name)
        f.write_text(text, encoding="utf-8")
        print(f"{name[:-4]}：{f}")
    print("续写稿只放新写的部分，不要把原文再贴一遍；人物设定一行一个「人物：名字，男/女，多少岁，身份」。")
    return 0


def cmd_check(a):
    po, orig = read(a.orig, "原文")
    pn, new = read(a.new, "续写稿" if a.mode == "续写" else "扩写稿")
    setting = None
    if a.setting:
        _, st = read(a.setting, "人物设定")
        setting = R.read_setting(st)
    issues, so, sn = R.check(orig, new, target(a.target), a.mode, setting)
    label = "续写" if a.mode == "续写" else "扩写"
    print(f"【原文 {po.name}】vs【{label} {pn.name}】")
    rows = (("字数", "{:.0f}"), ("平均句长", "{:.0f} 字"), ("平均段长", "{:.0f} 字"), ("对话占比", "{:.0%}"))
    print(f"  {'':8}{'原文':>10}{label:>10}")
    for k, f in rows:
        print(f"  {k:8}{f.format(so[k]):>10}{f.format(sn[k]):>10}")
    if setting and setting[0]:
        print(f"  人物设定：{'、'.join(f'{k}（' + '，'.join(str(v[x]) for x in ('性别', '年龄') if x in v) + '）' for k, v in setting[0].items())}")
    if not issues:
        print("  没发现问题。")
    show(issues)
    nbad = sum(1 for x in issues if x[0] == "✘")
    print(f"\n{nbad} 个要改，{len(issues) - nbad} 个提醒。机器只能查字数、重复、名字和风格的大概，情节通不通、人物性格对不对要人读一遍。")
    return 1 if nbad else 0


def cmd_merge(a):
    po, orig = read(a.orig, "原文")
    _, new = read(a.new, "续写稿")
    fmt = "docx" if (a.out and a.out.lower().endswith(".docx")) or (not a.out and a.docx) else "txt"
    out = hk.new_path(Path(a.out).expanduser() if a.out else po.with_name(po.stem + f"-续写.{fmt}"))
    title = a.title or po.stem
    if fmt == "txt":
        sep = "\n\n" + ("* * *\n\n" if a.mark else "")
        out.write_text(orig.rstrip() + sep + new.strip() + "\n", encoding="utf-8")
    else:
        from docx import Document
        from docx.oxml.ns import qn
        from docx.shared import Pt, RGBColor
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        doc = Document()
        st = doc.styles["Normal"]
        st.font.size = Pt(12)
        st.element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "宋体")
        doc.add_heading(title, level=1)

        def add(text, grey=False):
            for p in R.paras(text):
                par = doc.add_paragraph()
                par.paragraph_format.first_line_indent = Pt(24)
                par.paragraph_format.line_spacing = 1.5
                r = par.add_run(re.sub(r"^#+\s*", "", p))
                if grey:
                    r.font.color.rgb = RGBColor(0x66, 0x66, 0x66)
        add(orig, grey=a.mark)
        if a.mark:
            sp = doc.add_paragraph("—— 以下是续写 ——")
            sp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        add(new)
        doc.save(out)
    print(f"合好的稿子：{out}（原文 {R.chars(orig)} 字 + 续写 {R.chars(new)} 字）")
    if a.mark:
        print("加了「以下是续写」分隔线，原文是灰字；交稿前去掉分隔线，或者不加 --mark 重出一份。")
    return 0


def doctor():
    import docx
    print(f"Python {sys.version.split()[0]}，python-docx {getattr(docx, '__version__', '已装')}")
    print("这个技能不联网、不用 Key。")
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="cw.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("sample", help="原文、续写、人物设定示例")
    c.add_argument("--out", help="放到哪个文件夹")
    c = s.add_parser("check", help="比对原文和续写（扩写）稿")
    c.add_argument("orig", help="原文")
    c.add_argument("new", help="续写稿或扩写稿")
    c.add_argument("--target", help="目标字数，比如 2000")
    c.add_argument("--mode", default="续写", choices=["续写", "扩写"])
    c.add_argument("--setting", help="人物设定文件")
    c = s.add_parser("merge", help="原文和续写合成一份")
    c.add_argument("orig")
    c.add_argument("new")
    c.add_argument("--out", help="输出文件，.docx 或 .txt")
    c.add_argument("--docx", action="store_true", help="出 Word")
    c.add_argument("--title", help="Word 里的标题")
    c.add_argument("--mark", action="store_true", help="标出哪里开始是续写")
    return hk.run(p, {"sample": cmd_sample, "check": cmd_check, "merge": cmd_merge}, argv)


if __name__ == "__main__":
    sys.exit(main())
