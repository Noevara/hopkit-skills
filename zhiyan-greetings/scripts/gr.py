"""祝福语·贺卡：给一串人写祝福（爸妈、长辈、老师、领导、客户、朋友），本机核对称呼、节日写没写错、生肖年份、
忌讳词、对长辈的语气、几条是不是一样（群发痕迹）、字数；算节日是哪天；出贺卡图片（一人一张）、打印 PDF、群发表 Excel、Word。本机运行，免费，不联网。"""
from __future__ import annotations

import argparse
import datetime as dt
import io
import re
import sys
from pathlib import Path

import gr_draw as D
import gr_rules as R
import hk_route as hk

SAMPLES = {
    "春节": """# 2027 春节祝福
场合：春节
年份：2027
落款：小明
发送：微信

## 爸妈 | 父母
称呼：爸、妈
爸、妈，新年好！今年在外地，过年回家那几天总是待不够。羊年到了，希望你们少操心、多出去走走，爸的腰记得按时去理疗，妈别总舍不得开暖气。明年我争取多回来几趟。新春快乐，身体健康！

## 王建国 | 导师 | 62
称呼：王老师
王老师，新春快乐！感谢您这一年在论文上的指导，尤其是开题前那次逐字帮我改框架，让我少走了很多弯路。恭祝您和师母羊年吉祥，身体健康，万事顺意！

## 陈静 | 领导
称呼：陈总
陈总，新年好！这一年跟着您做华东区的项目，学到了很多。祝您和家人新春快乐，羊年顺遂，阖家幸福！

## 刘洋 | 大学室友
老刘，过年好！一晃毕业五年了，还记得大四那年咱俩在宿舍煮火锅守岁。今年你当爸爸了，祝你们一家三口羊年快乐，娃健健康康，你少熬夜！
""",
    "中秋": """# 中秋给客户的祝福
场合：中秋
落款：李华
发送：短信

## 张伟 | 客户
称呼：张总
张总，中秋快乐！感谢您今年对我们的信任和支持，月圆人团圆，祝您和家人阖家幸福、事业兴旺！

## 赵敏 | 客户
称呼：赵经理
赵经理，中秋快乐！今年仓储项目合作很顺利，多亏您那边协调。祝您中秋团圆，工作顺利！
""",
    "生日": """# 生日祝福
场合：生日
落款：外孙 小宇

## 外婆 | 外婆 | 80
外婆，生日快乐！祝您八十大寿福如东海、寿比南山！小时候每个暑假都在您那儿过，您做的糖醋排骨我到现在都记得。今年过年我一定回去陪您。
""",
}


def fmt(d):
    return f"{d.year}年{d.month}月{d.day}日"


def show(rows):
    for r in rows:
        lv, msg = r[0], r[1]
        tip = r[2] if len(r) > 2 else ""
        print(f"  {lv} {msg}" + (f"：{tip}" if tip else ""))


def cmd_sample(a):
    k = R.norm_occ(a.kind)
    k = {"春节": "春节", "中秋": "中秋", "生日": "生日"}.get(k)
    if not k:
        raise hk.UserError(f"示例有：{'、'.join(SAMPLES)}")
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path(f"{k}祝福示例.md"))
    out.write_text(SAMPLES[k], encoding="utf-8")
    print(f"示例：{out}")
    print("示例里的人和事都是编的，看格式就行；祝福语要写你和对方之间真的事。")
    return 0


def cmd_check(a):
    b = R.parse(a.file, a.occasion, a.year, a.sign)
    today = R.parse_day(a.today) if a.today else dt.date.today()
    occ = b.occ or "（没写场合）"
    head = f"场合：{occ}，{len(b.people)} 个人"
    if b.occ in dict(R.FESTS):
        d, y = R.next_date(b.occ, today) if not b.head.get("年份") else (R.fest_date(b.occ, R.year_of(b, today)), R.year_of(b, today))
        head += f"；{y} 年{b.occ}是 {fmt(d)}（星期{R.WEEK[d.weekday()]}，{R.lunar_text(d)}）"
    print(head + "\n")
    if not b.occ:
        print("  提醒 开头没写「场合：」，节日对不对、忌讳词没法查\n")
    nbad = nall = 0
    for i, p in enumerate(b.people):
        rows = R.check_one(p, b, today, [o for j, o in enumerate(b.people) if j != i])
        n = len(re.sub(r"\s", "", p["text"]))
        print(f"【{p['name']}】" + (p["rel"] and f"{p['rel']}，") + f"{n} 字" + ("" if rows else "，没发现问题"))
        show(rows)
        nbad += sum(1 for r in rows if r[0] == "✘")
        nall += len(rows)
    print(f"\n{nbad} 个要改，{nall - nbad} 个提醒。")
    return 1 if nbad else 0


def cmd_dates(a):
    today = R.parse_day(a.today) if a.today else dt.date.today()
    year = a.year or today.year
    names = [R.norm_occ(x) for x in re.split(r"[,，、\s]+", a.which or "") if x] or [f for f, _ in R.FESTS]
    bad = [x for x in names if x not in dict(R.FESTS)]
    if bad:
        raise hk.UserError(f"没有这个节日：{'、'.join(bad)}；能查：{'、'.join(f for f, _ in R.FESTS)}")
    rows = sorted(((R.fest_date(x, year) if a.year else R.next_date(x, today)[0]), x) for x in names)
    sx, gz = R.zodiac(year)
    print(f"{year} 年是{sx}年（{gz}年，从春节 {fmt(R.fest_date('春节', year))} 算起）" if a.year else f"今天 {fmt(today)}，接下来：")
    for d, x in rows:
        left = (d - today).days
        print(f"  {fmt(d):<12} 星期{R.WEEK[d.weekday()]}  {x:<4} {R.lunar_text(d)}" + (f"  还有 {left} 天" if 0 <= left <= 400 else ""))
    print("\n公历节日是固定的；春节、端午、中秋等按农历算，母亲节是五月第二个星期日，父亲节是六月第三个星期日。")
    return 0


def blocks(p, b, a):
    B = D.Block
    occ = b.occ
    title = a.title or b.head.get("卡片标题") or TITLES.get(occ, occ and f"{occ}快乐" or "祝福")
    to = p["to"] or p["name"]
    text = p["text"]
    lines = [x for x in text.split("\n") if x.strip()]
    first = re.match(r"^(.{1,12}?)[，,：:！!]", lines[0]) if lines else None
    call = ""
    if first and any(k in first[1] for k in (to, p["name"], p["rel"]) if k):
        call = first[1]
        lines[0] = lines[0][first.end():].lstrip()
        if not lines[0]:
            lines = lines[1:]
    sign = b.head.get("落款", "")
    out = [B("text", title, "title", 92, "title", after=10, spacing=12), B("rule"), B("gap", size=34)]
    out.append(B("text", (call or to) + "：", "serif", 46, "text", align="left", after=6))
    out.append(B("text", "\n".join(lines), "serif", 44, "text", align="left", indent=True, line=1.75, after=30))
    if sign:
        out.append(B("text", sign, "serif", 42, "sub", align="right", after=4))
    if a.date:
        out.append(B("text", a.date, "serif", 36, "sub", align="right"))
    return out


TITLES = {"春节": "新春快乐", "除夕": "除夕快乐", "元旦": "元旦快乐", "中秋": "中秋快乐", "端午": "端午安康", "生日": "生日快乐",
          "婚礼": "新婚快乐", "教师节": "教师节快乐", "母亲节": "母亲节快乐", "父亲节": "父亲节快乐", "重阳": "重阳安康",
          "元宵": "元宵快乐", "国庆": "国庆快乐", "圣诞": "圣诞快乐", "七夕": "七夕快乐", "乔迁": "乔迁之喜", "开业": "开业大吉",
          "满月": "满月之喜", "毕业": "毕业快乐", "升学": "金榜题名", "退休": "退休快乐", "慰问": "早日康复", "冬至": "冬至安康",
          "清明": "清明安康", "感恩节": "感恩有你", "妇女节": "节日快乐", "劳动节": "劳动节快乐", "儿童节": "儿童节快乐"}
STYLE_OF = {"春节": "红金", "除夕": "红金", "元宵": "红金", "婚礼": "红金", "生日": "中国红", "开业": "红金", "乔迁": "中国红",
            "满月": "粉色", "中秋": "月白", "教师节": "森林绿", "母亲节": "粉色", "七夕": "粉色", "慰问": "简约", "清明": "简约"}


def safe(s):
    return re.sub(r'[\\/:*?"<>|\s]+', "_", s)[:30] or "卡片"


def cmd_card(a):
    b = R.parse(a.file, a.occasion, a.year, a.sign)
    if b.occ in ("吊唁",):
        raise hk.UserError("吊唁不出贺卡，用素色卡片手写或者只发文字")
    style = a.style or STYLE_OF.get(b.occ, "白金")
    if style not in D.STYLES:
        raise hk.UserError(f"样式有：{'、'.join(D.STYLES)}")
    people = [p for p in b.people if p["text"]]
    if a.only:
        want = set(re.split(r"[,，、\s]+", a.only))
        people = [p for p in people if p["name"] in want]
    if not people:
        raise hk.UserError("没有写了祝福语的人")
    folder = hk.new_path(Path(a.out).expanduser() if a.out else Path(f"{b.occ or '祝福'}贺卡"))
    folder.mkdir(parents=True)
    jpgs = []
    for i, p in enumerate(people, 1):
        img = D.render(blocks(p, b, a), a.size, style, a.font)
        img.save(folder / f"{i:02d}-{safe(p['name'])}.png", dpi=(D.SIZES[a.size][2],) * 2)
        if a.pdf:
            buf = io.BytesIO()
            img.save(buf, "JPEG", quality=90, dpi=(D.SIZES[a.size][2],) * 2)
            jpgs.append(buf.getvalue())
    print(f"贺卡：{folder}/（{len(people)} 张，{a.size}，{style}）")
    if jpgs:
        D.pdf(jpgs, folder / "全部-打印用.pdf", a.size)
        print(f"打印用：{folder / '全部-打印用.pdf'}（一张一页）")
    today = dt.date.today()
    bad = [(p["name"], r) for i, p in enumerate(people) for r in R.check_one(p, b, today, [o for o in people if o is not p]) if r[0] == "✘"]
    for n, r in bad:
        print(f"  ✘ 【{n}】{r[1]}")
    if bad:
        print(f"{len(bad)} 个要改，图已经按现在的内容出了，改完再出一次")
    return 0


def cmd_sheet(a):
    b = R.parse(a.file, a.occasion, a.year, a.sign)
    today = dt.date.today()
    sign = b.head.get("落款", "")
    if a.xlsx is not None:
        from openpyxl import Workbook
        from openpyxl.styles import Alignment, Font, PatternFill
        out = hk.new_path(Path(a.xlsx).expanduser() if a.xlsx else Path(f"{b.occ or '祝福'}群发表.xlsx"))
        wb = Workbook()
        ws = wb.active
        ws.title = "祝福语"
        ws.append(["序号", "名字", "关系", "称呼", "祝福语（可直接复制）", "字数", "要改", "提醒", "发了没"])
        for i, p in enumerate(b.people, 1):
            rows = R.check_one(p, b, today, [o for o in b.people if o is not p])
            body = p["text"] + (f"\n——{sign}" if sign and sign not in p["text"] else "")
            ws.append([i, p["name"], p["rel"], p["to"], body, len(re.sub(r"\s", "", p["text"])),
                       "；".join(r[1] for r in rows if r[0] == "✘"), "；".join(r[1] for r in rows if r[0] != "✘"), None])
        for c in ws[1]:
            c.font = Font(bold=True)
            c.fill = PatternFill("solid", fgColor="FCE4D6")
        for row in ws.iter_rows(min_row=2):
            for c in row:
                c.alignment = Alignment(vertical="top", wrap_text=True)
        for col, w in zip("ABCDEFGHI", (6, 10, 10, 10, 60, 7, 26, 30, 8)):
            ws.column_dimensions[col].width = w
        ws.freeze_panes = "C2"
        wb.save(out)
        print(f"群发表：{out}（一人一行，祝福语那一格直接复制去发，发完在最后一列打勾）")
    if a.word is not None:
        from docx import Document
        from docx.oxml.ns import qn
        from docx.shared import Pt
        out = hk.new_path(Path(a.word).expanduser() if a.word else Path(f"{b.occ or '祝福'}祝福语.docx"))
        doc = Document()
        st = doc.styles["Normal"]
        st.font.name = "Times New Roman"
        st.element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "宋体")
        st.font.size = Pt(12)
        doc.add_heading(b.head.get("标题") or f"{b.occ}祝福", 1)
        for p in b.people:
            doc.add_heading(p["name"] + (f"（{p['rel']}）" if p["rel"] else ""), 2)
            for x in p["text"].split("\n"):
                doc.add_paragraph(x)
            if sign:
                doc.add_paragraph(sign).alignment = 2
        doc.save(out)
        print(f"Word：{out}")
    if a.xlsx is None and a.word is None:
        for p in b.people:
            print(f"【{p['name']}】\n{p['text']}" + (f"\n——{sign}" if sign else "") + "\n")
    return 0


def doctor():
    import PIL
    import docx  # noqa: F401
    import lunar_python  # noqa: F401
    import openpyxl
    print(f"Python {sys.version.split()[0]}，Pillow {PIL.__version__}，openpyxl {openpyxl.__version__}，lunar_python 可用")
    p, _ = D.font_path("serif")
    print(f"中文字体：{p}")
    print("这个技能不联网、不用 Key。")
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="gr.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("sample", help="示例：春节、中秋、生日")
    c.add_argument("kind", nargs="?", default="春节")
    c.add_argument("--out")
    c = s.add_parser("dates", help="节日是哪天")
    c.add_argument("which", nargs="?", help="春节,中秋,母亲节…，不写列出全部")
    c.add_argument("--year", type=int)
    c.add_argument("--today", help=argparse.SUPPRESS)
    for name, hp in (("check", "核对祝福语"), ("card", "出贺卡图片"), ("sheet", "出群发表 Excel / Word")):
        c = s.add_parser(name, help=hp)
        c.add_argument("file")
        c.add_argument("--occasion", help="场合：春节、中秋、生日、婚礼…（文件里写了就不用）")
        c.add_argument("--year", type=int)
        c.add_argument("--sign", help="落款")
        if name == "check":
            c.add_argument("--today", help=argparse.SUPPRESS)
        if name == "card":
            c.add_argument("--style", help="、".join(D.STYLES))
            c.add_argument("--size", default="手机", choices=list(D.SIZES))
            c.add_argument("--title", help="卡片标题，默认按场合")
            c.add_argument("--date", help="落款下面的日期，比如 2027年春节")
            c.add_argument("--only", help="只出这几个人，逗号分开")
            c.add_argument("--pdf", action="store_true", help="另出一份打印用 PDF")
            c.add_argument("--font", help="字体文件")
            c.add_argument("--out", help="放图片的文件夹")
        if name == "sheet":
            c.add_argument("--xlsx", nargs="?", const="")
            c.add_argument("--word", nargs="?", const="")
    return hk.run(p, {"sample": cmd_sample, "check": cmd_check, "dates": cmd_dates, "card": cmd_card, "sheet": cmd_sheet}, argv)


if __name__ == "__main__":
    sys.exit(main())
